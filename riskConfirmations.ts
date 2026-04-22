import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { requireProjectAccess, requirePermission, PERMISSIONS, isSuperAdmin } from "./rbac";
import { api } from "./_generated/api";

export const getConfirmations = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args): Promise<any[]> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    const canAccess = await ctx.runQuery(api.rbac.canAccessProject, { projectId: args.auditProjectId });
    if (!canAccess) return [];

    // Check if user can view supporting documents (Manager and above)
    const canViewSupportingDocs: boolean = await ctx.runQuery(api.rbac.hasPermission, {
      permission: PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
      projectId: args.auditProjectId,
    });

    const confirmations = await ctx.db
      .query("riskConfirmations")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    return await Promise.all(
      confirmations.map(async (confirmation): Promise<any> => {
        const assignedUser = confirmation.assignedTo ? await ctx.db.get(confirmation.assignedTo) : null;
        const reviewedUser = confirmation.reviewedBy ? await ctx.db.get(confirmation.reviewedBy) : null;

        return {
          ...confirmation,
          // Auditors receive empty supporting documents array
          supportingDocuments: canViewSupportingDocs ? confirmation.supportingDocuments : [],
          assignedUser: assignedUser as any,
          reviewedUser: reviewedUser as any,
          canViewSupportingDocuments: canViewSupportingDocs,
          canRemoveSupportingDocuments: canViewSupportingDocs, // same threshold
        };
      })
    );
  },
});

export const getConfirmation = query({
  args: {
    auditProjectId: v.id("auditProjects"),
    riskDescription: v.string(),
  },
  handler: async (ctx, args): Promise<any> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;

    const canAccess = await ctx.runQuery(api.rbac.canAccessProject, { projectId: args.auditProjectId });
    if (!canAccess) return null;

    const canViewSupportingDocs: boolean = await ctx.runQuery(api.rbac.hasPermission, {
      permission: PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
      projectId: args.auditProjectId,
    });

    const confirmation = await ctx.db
      .query("riskConfirmations")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .filter((q) => q.eq(q.field("riskDescription"), args.riskDescription))
      .first();

    if (!confirmation) return null;

    const assignedUser = confirmation.assignedTo ? await ctx.db.get(confirmation.assignedTo) : null;
    const reviewedUser = confirmation.reviewedBy ? await ctx.db.get(confirmation.reviewedBy) : null;

    return {
      ...confirmation,
      supportingDocuments: canViewSupportingDocs ? confirmation.supportingDocuments : [],
      assignedUser: assignedUser as any,
      reviewedUser: reviewedUser as any,
      canViewSupportingDocuments: canViewSupportingDocs,
      canRemoveSupportingDocuments: canViewSupportingDocs,
    };
  },
});

export const createOrUpdateConfirmation = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    riskDescription: v.string(),
    confirmationStatus: v.union(
      v.literal("pending"),
      v.literal("confirmed"),
      v.literal("not_confirmed"),
      v.literal("requires_review")
    ),
    evidenceDescription: v.string(),
    auditProcedures: v.string(),
    findings: v.string(),
    conclusion: v.string(),
    assignedTo: v.optional(v.id("users")),
    supportingDocuments: v.optional(v.array(v.id("_storage"))),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Unauthenticated");

    await requireProjectAccess(ctx, args.auditProjectId);
    await requirePermission(ctx, PERMISSIONS.EDIT_RISK_CONFIRMATION, args.auditProjectId);

    // Check if the user is trying to add supporting documents — only Manager+ can do this
    let supportingDocs: any[] | undefined;
    if (args.supportingDocuments && args.supportingDocuments.length > 0) {
      const canManageDocs: boolean = await ctx.runQuery(api.rbac.hasPermission, {
        permission: PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
        projectId: args.auditProjectId,
      });
      if (!canManageDocs) {
        throw new Error("Auditors cannot add supporting documents");
      }
      supportingDocs = args.supportingDocuments;
    }

    const existing = await ctx.db
      .query("riskConfirmations")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .filter((q) => q.eq(q.field("riskDescription"), args.riskDescription))
      .first();

    const data: any = {
      auditProjectId: args.auditProjectId,
      riskDescription: args.riskDescription,
      confirmationStatus: args.confirmationStatus,
      evidenceDescription: args.evidenceDescription,
      auditProcedures: args.auditProcedures,
      findings: args.findings,
      conclusion: args.conclusion,
      assignedTo: args.assignedTo,
      completedAt: args.confirmationStatus === "confirmed" ? Date.now() : undefined,
    };

    // Only update supporting documents if provided and user has permission
    if (supportingDocs !== undefined) {
      data.supportingDocuments = supportingDocs;
    } else if (!existing) {
      data.supportingDocuments = [];
    }

    let confirmationId;
    if (existing) {
      await ctx.db.patch(existing._id, data);
      confirmationId = existing._id;
    } else {
      confirmationId = await ctx.db.insert("riskConfirmations", data);
    }

    return confirmationId;
  },
});

export const removeSupportingDocument = mutation({
  args: {
    confirmationId: v.id("riskConfirmations"),
    storageId: v.id("_storage"),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Unauthenticated");

    const confirmation = await ctx.db.get(args.confirmationId);
    if (!confirmation) throw new Error("Confirmation not found");

    // Only Manager and above can remove supporting documents
    await requirePermission(ctx, PERMISSIONS.REMOVE_SUPPORTING_DOCUMENTS, confirmation.auditProjectId);

    const updated = confirmation.supportingDocuments.filter((id: any) => id !== args.storageId);
    await ctx.db.patch(args.confirmationId, { supportingDocuments: updated });

    return true;
  },
});

export const deleteConfirmation = mutation({
  args: { confirmationId: v.id("riskConfirmations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Unauthenticated");

    const confirmation = await ctx.db.get(args.confirmationId);
    if (!confirmation) throw new Error("Not found");

    // Only Manager and above can delete confirmations
    await requirePermission(ctx, PERMISSIONS.APPROVE_RISK_CONFIRMATION, confirmation.auditProjectId);

    await ctx.db.delete(args.confirmationId);
  },
});

export const markAsReviewed = mutation({
  args: { confirmationId: v.id("riskConfirmations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Unauthenticated");

    await ctx.db.patch(args.confirmationId, { reviewedBy: userId });
  },
});

export const getMyConfirmations = query({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];
    return await ctx.db
      .query("riskConfirmations")
      .withIndex("by_assigned_to", (q) => q.eq("assignedTo", userId))
      .collect();
  },
});
