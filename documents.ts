import { mutation, query } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { requirePermission, requireProjectAccess, PERMISSIONS, isSuperAdmin } from "./rbac";
import { api } from "./_generated/api";

export const generateUploadUrl = mutation({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");
    return await ctx.storage.generateUploadUrl();
  },
});

export const saveDocument = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    step: v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("general")
    ),
    documentName: v.string(),
    documentType: v.union(
      v.literal("pdf"),
      v.literal("image"),
      v.literal("excel"),
      v.literal("xlsx"),
      v.literal("word"),
      v.literal("other")
    ),
    fileExtension: v.string(),
    fileSize: v.number(),
    storageId: v.id("_storage"),
    relatedRisk: v.optional(v.string()),
    tags: v.optional(v.array(v.string())),
    description: v.optional(v.string()),
    isConfidential: v.optional(v.boolean()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    // All roles can upload — but they must have project access
    await requireProjectAccess(ctx, args.auditProjectId);
    await requirePermission(ctx, PERMISSIONS.UPLOAD_DOCUMENTS, args.auditProjectId);

    const documentId = await ctx.db.insert("auditDocuments", {
      auditProjectId: args.auditProjectId,
      step: args.step,
      documentName: args.documentName,
      documentType: args.documentType,
      fileExtension: args.fileExtension,
      fileSize: args.fileSize,
      storageId: args.storageId,
      uploadedBy: userId,
      uploadedAt: Date.now(),
      relatedRisk: args.relatedRisk,
      tags: args.tags || [],
      description: args.description,
      isConfidential: args.isConfidential || false,
    });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "UPLOAD_DOCUMENT",
      entityType: "auditDocument",
      entityId: documentId,
      details: `Uploaded: ${args.documentName}`,
      timestamp: Date.now(),
    });

    return documentId;
  },
});

export const getDocuments = query({
  args: {
    auditProjectId: v.id("auditProjects"),
    step: v.optional(v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("general")
    )),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) return [];

    const canAccess = await ctx.runQuery(api.rbac.canAccessProject, { projectId: args.auditProjectId });
    if (!canAccess) return [];

    let documents = args.step
      ? await ctx.db
          .query("auditDocuments")
          .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
          .filter((q) => q.eq(q.field("step"), args.step!))
          .collect()
      : await ctx.db
          .query("auditDocuments")
          .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
          .collect();

    const documentsWithDetails = await Promise.all(
      documents.map(async (doc) => {
        const url = await ctx.storage.getUrl(doc.storageId);
        const uploadedBy = await ctx.db.get(doc.uploadedBy);
        return { ...doc, url, uploadedByUser: uploadedBy };
      })
    );

    return documentsWithDetails;
  },
});

export const deleteDocument = mutation({
  args: { documentId: v.id("auditDocuments") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const document = await ctx.db.get(args.documentId);
    if (!document) throw new Error("Document not found");

    // Only Manager and above can delete documents (Auditors cannot)
    await requirePermission(ctx, PERMISSIONS.DELETE_DOCUMENTS, document.auditProjectId);

    await ctx.storage.delete(document.storageId);
    await ctx.db.delete(args.documentId);

    await ctx.db.insert("activityLog", {
      auditProjectId: document.auditProjectId,
      userId,
      action: "DELETE_DOCUMENT",
      entityType: "auditDocument",
      entityId: args.documentId,
      details: `Deleted: ${document.documentName}`,
      timestamp: Date.now(),
    });
  },
});

export const getDocumentsByUser = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];
    return await ctx.db
      .query("auditDocuments")
      .withIndex("by_uploaded_by", (q) => q.eq("uploadedBy", userId))
      .filter((q) => q.eq(q.field("auditProjectId"), args.auditProjectId))
      .collect();
  },
});

export const getStorageUrls = query({
  args: { storageIds: v.array(v.id("_storage")) },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];
    return await Promise.all(
      args.storageIds.map(async (storageId) => {
        const url = await ctx.storage.getUrl(storageId);
        return { storageId, url };
      })
    );
  },
});