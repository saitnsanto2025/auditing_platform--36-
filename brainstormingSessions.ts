import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { Id } from "./_generated/dataModel";
import { api } from "./_generated/api";
import { PERMISSIONS } from "./rbac";

export const getSession = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (!planning) {
      return null;
    }

    // Get team members from audit timetable for autocomplete suggestions
    const teamMembers = planning.auditTimetable?.map(entry => ({
      name: entry.teamMember,
      userId: entry.userId,
      role: entry.role,
    })) || [];

    const session = await ctx.db
      .query("brainstormingSessions")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    // If no session exists yet, return structure with empty selected risks
    if (!session) {
      const selectedRisks = planning.identifiedRisks.map((risk) => ({
        ...risk,
        selected: false,
        priority: 1,
        auditApproach: "",
        estimatedHours: 0,
        assignedTo: "",
        assignedToUserId: undefined,
        notes: "",
      }));

      return {
        _id: undefined,
        auditProjectId: args.auditProjectId,
        selectedRisks,
        sessionNotes: "",
        participantIds: [],
        sessionDate: new Date().toISOString().split('T')[0],
        teamMembers,
      };
    }

    const selectedRisks = planning.identifiedRisks.map((risk) => {
      const sessionRisk = session.selectedRisks.find(sr => sr.risk === risk.description);
      const selected = !!sessionRisk;
      
      // Find the assigned team member name
      let assignedToName = "";
      if (sessionRisk?.assignedTo) {
        const teamMember = teamMembers.find(tm => tm.userId === sessionRisk.assignedTo);
        assignedToName = teamMember?.name || "";
      }
      
      return {
        ...risk,
        selected,
        priority: sessionRisk ? 
          (sessionRisk.priority === "high" ? 5 : sessionRisk.priority === "medium" ? 3 : 1) : 1,
        auditApproach: sessionRisk?.auditApproach || "",
        estimatedHours: sessionRisk?.estimatedHours || 0,
        assignedTo: sessionRisk?.assignedToName || assignedToName, // Use stored name or fallback to lookup
        assignedToUserId: sessionRisk?.assignedTo,
        notes: sessionRisk?.notes || "",
      };
    });

    return {
      _id: session._id,
      auditProjectId: session.auditProjectId,
      selectedRisks,
      sessionNotes: session.notes,
      participantIds: session.participants,
      sessionDate: session.sessionDate,
      teamMembers, // Return team members for autocomplete
    };
  },
});

export const createOrUpdateSession = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    selectedRisks: v.array(v.object({
      riskId: v.optional(v.id("riskTemplates")),
      customRisk: v.optional(v.string()),
      description: v.string(),
      category: v.string(),
      severity: v.string(),
      likelihood: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      impact: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      mitigationStrategy: v.optional(v.string()),
      selected: v.boolean(),
      priority: v.number(),
      auditApproach: v.string(),
      estimatedHours: v.number(),
      assignedTo: v.optional(v.string()), // Team member name typed by user
      assignedToUserId: v.optional(v.string()), // User ID for assignment
      notes: v.string(),
    })),
    sessionNotes: v.string(),
    sessionDate: v.string(),
    participantIds: v.array(v.id("users")),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    // Auditors are view-only in brainstorming — only manager and above can write
    const canEdit = await ctx.runQuery(api.rbac.hasPermission, {
      permission: PERMISSIONS.EDIT_BRAINSTORMING,
      projectId: args.auditProjectId,
    });
    if (!canEdit) {
      throw new Error("Access denied: You have view-only access to the brainstorming session");
    }

    // Get planning to access timetable
    const planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (!planning) {
      throw new Error("Planning not found");
    }

    // Create a map of team member names to user IDs from the timetable
    // This map is case-insensitive for better matching
    const teamMemberToUserIdMap = new Map(
      (planning.auditTimetable || [])
        .filter(entry => entry.userId)
        .map(entry => [entry.teamMember.toLowerCase().trim(), entry.userId])
    );

    const existingSession = await ctx.db
      .query("brainstormingSessions")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    const transformedRisks = args.selectedRisks
      .filter(risk => risk.selected)
      .map(risk => {
        let priorityLevel: "low" | "medium" | "high";
        if (risk.priority >= 4) {
          priorityLevel = "high";
        } else if (risk.priority >= 2) {
          priorityLevel = "medium";
        } else {
          priorityLevel = "low";
        }

        // Use assignedToUserId directly if provided, otherwise fall back to name mapping
        let assignedUserId = undefined;
        if (risk.assignedToUserId && risk.assignedToUserId.trim() !== "") {
          assignedUserId = risk.assignedToUserId as Id<"users">;
        } else if (risk.assignedTo && risk.assignedTo.trim() !== "") {
          const normalizedName = risk.assignedTo.toLowerCase().trim();
          assignedUserId = teamMemberToUserIdMap.get(normalizedName);
          // If name doesn't match any timetable entry, assignedUserId stays undefined
          // but assignedToName is always preserved below so display never shows a raw ID
        }

        return {
          risk: risk.description,
          priority: priorityLevel,
          assignedTo: assignedUserId,
          assignedToName: risk.assignedTo || "", // Always store name string for display
          estimatedHours: risk.estimatedHours,
          auditApproach: risk.auditApproach || undefined,
          notes: risk.notes || undefined,
        };
      });

    const sessionData = {
      auditProjectId: args.auditProjectId,
      auditManagerId: userId,
      facilitatedBy: userId,
      sessionDate: args.sessionDate,
      participants: args.participantIds,
      reviewedRisks: args.selectedRisks.map(r => r.description),
      selectedRisks: transformedRisks,
      rejectedRisks: args.selectedRisks
        .filter(risk => !risk.selected)
        .map(risk => ({
          risk: risk.description,
          reason: risk.notes || "Not selected during brainstorming session",
          rejectedBy: userId,
        })),
      resourceAllocation: `Total estimated hours: ${args.selectedRisks.reduce((sum, r) => sum + (r.selected ? r.estimatedHours : 0), 0)}`,
      notes: args.sessionNotes,
      sessionStatus: "completed" as const,
    };

    if (existingSession) {
      await ctx.db.patch(existingSession._id, sessionData);
      return existingSession._id;
    } else {
      const sessionId = await ctx.db.insert("brainstormingSessions", sessionData);
      return sessionId;
    }
  },
});

export const getSessions = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const sessions = await ctx.db
      .query("brainstormingSessions")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    return sessions;
  },
});

export const deleteSession = mutation({
  args: { sessionId: v.id("brainstormingSessions") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    await ctx.db.delete(args.sessionId);
  },
});