import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { requireProjectAccess, requirePermission, PERMISSIONS, isSuperAdmin, ROLE_HIERARCHY } from "./rbac";
import { api } from "./_generated/api";

// ─── Timetable helpers ────────────────────────────────────────────────────────

const startOfTodayUtc = () => {
  const now = new Date();
  return Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate());
};

const endDateReached = (endDate?: string) => {
  if (!endDate) return false;
  const parsed = new Date(`${endDate}T00:00:00.000Z`).getTime();
  if (Number.isNaN(parsed)) return false;
  return startOfTodayUtc() >= parsed;
};

const sameTimetableEntry = (a: any, b: any) =>
  a.teamMember === b.teamMember &&
  a.userId === b.userId &&
  a.role === b.role &&
  a.startDate === b.startDate &&
  a.endDate === b.endDate &&
  a.responsibilities === b.responsibilities &&
  (a.estimatedHours ?? null) === (b.estimatedHours ?? null);

const assertAuditorTimetableUpdateAllowed = (
  previous: any[],
  next: any[],
  currentUserId: string
) => {
  if (previous.length !== next.length) {
    throw new Error("Auditors cannot add or remove timetable entries");
  }
  for (let i = 0; i < previous.length; i++) {
    const oldEntry = previous[i];
    const newEntry = next[i];
    if (sameTimetableEntry(oldEntry, newEntry)) continue;
    if (!oldEntry?.userId || oldEntry.userId !== currentUserId) {
      throw new Error("Auditors can only edit their own timetable assignment");
    }
    if (endDateReached(oldEntry.endDate)) {
      throw new Error("This timetable assignment is locked because the end date has been reached");
    }
    if (
      oldEntry.teamMember !== newEntry.teamMember ||
      oldEntry.userId !== newEntry.userId ||
      oldEntry.role !== newEntry.role ||
      oldEntry.startDate !== newEntry.startDate ||
      oldEntry.endDate !== newEntry.endDate
    ) {
      throw new Error("Auditors cannot change member, role, start date, or end date");
    }
  }
};

// ─── Query: get current user role in project context ─────────────────────────

export const getCurrentUserProjectRole = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;

    const superAdmin = await isSuperAdmin(ctx);
    if (superAdmin) {
      return { userId, role: "partner", isManagerLike: true, isAuditor: false, canEditPlanning: true };
    }

    const effectiveRole = await ctx.runQuery(api.rbac.getUserEffectiveRole, {
      projectId: args.auditProjectId,
    });

    const roleStr = effectiveRole as string | null;
    const isAuditor = roleStr === "auditor";
    const isManager = roleStr === "manager";
    // Manager and above can edit planning
    const canEditPlanning = !!(roleStr && ROLE_HIERARCHY[roleStr as keyof typeof ROLE_HIERARCHY] >= ROLE_HIERARCHY.manager);
    // "isManagerLike" means can manage timetable/users (manager and above)
    const isManagerLike = canEditPlanning;

    return {
      userId,
      role: roleStr || "auditor",
      isManagerLike,
      isAuditor,
      canEditPlanning,
    };
  },
});

// ─── Query: get planning data ─────────────────────────────────────────────────

export const getPlanning = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;
    const canAccess = await ctx.runQuery(api.rbac.canAccessProject, { projectId: args.auditProjectId });
    if (!canAccess) return null;
    return await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();
  },
});

// ─── Mutation: create or update full planning record ─────────────────────────
// Auditors are blocked from this mutation (view-only for planning)

export const createOrUpdatePlanning = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    identifiedRisks: v.array(v.object({
      riskId: v.optional(v.id("riskTemplates")),
      customRisk: v.optional(v.string()),
      description: v.string(),
      category: v.string(),
      severity: v.string(),
      likelihood: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      impact: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      mitigationStrategy: v.optional(v.string()),
    })),
    availableResources: v.string(),
    balanceSheetReferences: v.array(v.string()),
    seniorInterviews: v.array(v.object({
      seniorName: v.string(),
      position: v.string(),
      interviewDate: v.string(),
      informationObtained: v.string(),
      risksCovered: v.array(v.string()),
      interviewedBy: v.id("users"),
    })),
    auditTimetable: v.array(v.object({
      teamMember: v.string(),
      userId: v.optional(v.id("users")),
      role: v.string(),
      startDate: v.string(),
      endDate: v.string(),
      responsibilities: v.string(),
      estimatedHours: v.optional(v.number()),
    })),
    requiredDocuments: v.array(v.string()),
    obtainedDocuments: v.array(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    await requireProjectAccess(ctx, args.auditProjectId);
    // Manager and above can edit planning; auditors are view-only
    await requirePermission(ctx, PERMISSIONS.EDIT_PLANNING, args.auditProjectId);

    const effectiveRole = await ctx.runQuery(api.rbac.getUserEffectiveRole, { projectId: args.auditProjectId });
    const roleStr = effectiveRole as string | null;
    const isManagerLike = !!(roleStr && ROLE_HIERARCHY[roleStr as keyof typeof ROLE_HIERARCHY] >= ROLE_HIERARCHY.manager);
    const isAuditor = roleStr === "auditor";

    const existing = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (existing) {
      const previousTimetable = existing.auditTimetable || [];
      const nextTimetable = args.auditTimetable || [];
      const timetableChanged =
        previousTimetable.length !== nextTimetable.length ||
        previousTimetable.some((entry: any, i: number) => !sameTimetableEntry(entry, nextTimetable[i]));

      if (timetableChanged && !isManagerLike) {
        if (isAuditor) {
          assertAuditorTimetableUpdateAllowed(previousTimetable, nextTimetable, userId);
        } else {
          throw new Error("Only managers and above can modify the audit timetable");
        }
      }

      await ctx.db.patch(existing._id, {
        identifiedRisks: args.identifiedRisks,
        availableResources: args.availableResources,
        balanceSheetReferences: args.balanceSheetReferences,
        seniorInterviews: args.seniorInterviews,
        auditTimetable: args.auditTimetable,
        requiredDocuments: args.requiredDocuments,
        obtainedDocuments: args.obtainedDocuments,
        lastModifiedBy: userId,
        lastModifiedAt: Date.now(),
      });

      await ctx.db.insert("activityLog", {
        auditProjectId: args.auditProjectId,
        userId,
        action: "UPDATED_AUDIT_PLANNING",
        entityType: "auditPlanning",
        entityId: existing._id,
        details: "Updated planning details",
        timestamp: Date.now(),
      });

      return existing._id;
    } else {
      if (!isManagerLike && (args.auditTimetable || []).length > 0) {
        throw new Error("Only managers and above can create timetable entries");
      }

      const planningId = await ctx.db.insert("auditPlanning", {
        auditProjectId: args.auditProjectId,
        identifiedRisks: args.identifiedRisks,
        availableResources: args.availableResources,
        balanceSheetReferences: args.balanceSheetReferences,
        seniorInterviews: args.seniorInterviews,
        auditTimetable: args.auditTimetable,
        requiredDocuments: args.requiredDocuments,
        obtainedDocuments: args.obtainedDocuments,
        createdBy: userId,
        lastModifiedBy: userId,
        lastModifiedAt: Date.now(),
      });

      await ctx.db.insert("activityLog", {
        auditProjectId: args.auditProjectId,
        userId,
        action: "CREATED_AUDIT_PLANNING",
        entityType: "auditPlanning",
        entityId: planningId,
        details: "Created initial planning",
        timestamp: Date.now(),
      });

      return planningId;
    }
  },
});

// ─── addRisk — Manager and above ─────────────────────────────────────────────

export const addRisk = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    riskId: v.optional(v.id("riskTemplates")),
    customRisk: v.optional(v.string()),
    description: v.string(),
    category: v.string(),
    severity: v.string(),
    likelihood: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
    impact: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
    mitigationStrategy: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    await requireProjectAccess(ctx, args.auditProjectId);
    await requirePermission(ctx, PERMISSIONS.EDIT_PLANNING, args.auditProjectId);

    let planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (!planning) {
      const planningId = await ctx.db.insert("auditPlanning", {
        auditProjectId: args.auditProjectId,
        identifiedRisks: [],
        availableResources: "",
        balanceSheetReferences: [],
        seniorInterviews: [],
        auditTimetable: [],
        requiredDocuments: [],
        obtainedDocuments: [],
        createdBy: userId,
        lastModifiedBy: userId,
        lastModifiedAt: Date.now(),
      });
      planning = await ctx.db.get(planningId);
      if (!planning) throw new Error("Failed to create planning");
    }

    const newRisk = {
      riskId: args.riskId,
      customRisk: args.customRisk,
      description: args.description,
      category: args.category,
      severity: args.severity,
      likelihood: args.likelihood,
      impact: args.impact,
      mitigationStrategy: args.mitigationStrategy,
    };

    await ctx.db.patch(planning._id, {
      identifiedRisks: [...planning.identifiedRisks, newRisk],
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
    });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "ADD_RISK",
      entityType: "auditPlanning",
      entityId: planning._id,
      details: `Added risk: ${args.description}`,
      timestamp: Date.now(),
    });
  },
});

// ─── addSeniorInterview — Manager and above ───────────────────────────────────

export const addSeniorInterview = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    seniorName: v.string(),
    position: v.string(),
    interviewDate: v.string(),
    informationObtained: v.string(),
    risksCovered: v.array(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    await requireProjectAccess(ctx, args.auditProjectId);
    await requirePermission(ctx, PERMISSIONS.EDIT_PLANNING, args.auditProjectId);

    let planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (!planning) {
      const planningId = await ctx.db.insert("auditPlanning", {
        auditProjectId: args.auditProjectId,
        identifiedRisks: [],
        availableResources: "",
        balanceSheetReferences: [],
        seniorInterviews: [],
        auditTimetable: [],
        requiredDocuments: [],
        obtainedDocuments: [],
        createdBy: userId,
        lastModifiedBy: userId,
        lastModifiedAt: Date.now(),
      });
      planning = await ctx.db.get(planningId);
      if (!planning) throw new Error("Failed to create planning");
    }

    await ctx.db.patch(planning._id, {
      seniorInterviews: [
        ...(planning.seniorInterviews || []),
        {
          seniorName: args.seniorName,
          position: args.position,
          interviewDate: args.interviewDate,
          informationObtained: args.informationObtained,
          risksCovered: args.risksCovered,
          interviewedBy: userId,
        },
      ],
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
    });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "ADD_SENIOR_INTERVIEW",
      entityType: "auditPlanning",
      entityId: planning._id,
      details: `Interview with ${args.seniorName}`,
      timestamp: Date.now(),
    });
  },
});

// ─── addTimetableEntry — Manager and above only ───────────────────────────────

export const addTimetableEntry = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    teamMember: v.string(),
    userId: v.id("users"),
    role: v.string(),
    startDate: v.string(),
    endDate: v.string(),
    responsibilities: v.string(),
    estimatedHours: v.optional(v.number()),
  },
  handler: async (ctx, args) => {
    const currentUserId = await getAuthUserId(ctx);
    if (!currentUserId) throw new Error("Must be logged in");

    await requireProjectAccess(ctx, args.auditProjectId);
    // Only Manager and above can add timetable entries
    await requirePermission(ctx, PERMISSIONS.EDIT_PLANNING, args.auditProjectId);

    let planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (!planning) {
      const planningId = await ctx.db.insert("auditPlanning", {
        auditProjectId: args.auditProjectId,
        identifiedRisks: [],
        availableResources: "",
        balanceSheetReferences: [],
        seniorInterviews: [],
        auditTimetable: [],
        requiredDocuments: [],
        obtainedDocuments: [],
        createdBy: currentUserId,
        lastModifiedBy: currentUserId,
        lastModifiedAt: Date.now(),
      });
      planning = await ctx.db.get(planningId);
      if (!planning) throw new Error("Failed to create planning");
    }

    await ctx.db.patch(planning._id, {
      auditTimetable: [
        ...(planning.auditTimetable || []),
        {
          teamMember: args.teamMember,
          userId: args.userId,
          role: args.role,
          startDate: args.startDate,
          endDate: args.endDate,
          responsibilities: args.responsibilities,
          estimatedHours: args.estimatedHours,
        },
      ],
      lastModifiedBy: currentUserId,
      lastModifiedAt: Date.now(),
    });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId: currentUserId,
      action: "ADD_TIMETABLE_ENTRY",
      entityType: "auditPlanning",
      entityId: planning._id,
      details: `Added ${args.teamMember} to timetable`,
      timestamp: Date.now(),
    });
  },
});

// ─── updateDocumentStatus — Manager and above ────────────────────────────────

export const updateDocumentStatus = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    requiredDocuments: v.array(v.string()),
    obtainedDocuments: v.array(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    await requireProjectAccess(ctx, args.auditProjectId);
    await requirePermission(ctx, PERMISSIONS.EDIT_PLANNING, args.auditProjectId);

    let planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    if (!planning) {
      const planningId = await ctx.db.insert("auditPlanning", {
        auditProjectId: args.auditProjectId,
        identifiedRisks: [],
        availableResources: "",
        balanceSheetReferences: [],
        seniorInterviews: [],
        auditTimetable: [],
        requiredDocuments: [],
        obtainedDocuments: [],
        createdBy: userId,
        lastModifiedBy: userId,
        lastModifiedAt: Date.now(),
      });
      planning = await ctx.db.get(planningId);
      if (!planning) throw new Error("Failed to create planning");
    }

    await ctx.db.patch(planning._id, {
      requiredDocuments: args.requiredDocuments,
      obtainedDocuments: args.obtainedDocuments,
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
    });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "UPDATE_DOCUMENT_STATUS",
      entityType: "auditPlanning",
      entityId: planning._id,
      details: "Updated required and obtained documents",
      timestamp: Date.now(),
    });
  },
});