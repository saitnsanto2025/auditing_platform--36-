import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";

export const createRiskTemplate = mutation({
  args: {
    name: v.string(),
    description: v.string(),
    category: v.union(
      v.literal("financial"),
      v.literal("operational"),
      v.literal("compliance"),
      v.literal("strategic"),
      v.literal("reputational")
    ),
    severity: v.union(
      v.literal("low"),
      v.literal("medium"),
      v.literal("high"),
      v.literal("critical")
    ),
    likelihood: v.union(
      v.literal("low"),
      v.literal("medium"),
      v.literal("high")
    ),
    impact: v.union(
      v.literal("low"),
      v.literal("medium"),
      v.literal("high")
    ),
    mitigationStrategy: v.optional(v.string()),
    auditProcedures: v.array(v.string()),
    requiredEvidence: v.array(v.string()),
    isPublic: v.optional(v.boolean()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    return await ctx.db.insert("riskTemplates", {
      name: args.name,
      description: args.description,
      category: args.category,
      severity: args.severity,
      likelihood: args.likelihood,
      impact: args.impact,
      mitigationStrategy: args.mitigationStrategy,
      auditProcedures: args.auditProcedures,
      requiredEvidence: args.requiredEvidence,
      createdBy: userId,
      isPublic: args.isPublic || false,
    });
  },
});

export const getRiskTemplates = query({
  args: {
    category: v.optional(v.union(
      v.literal("financial"),
      v.literal("operational"),
      v.literal("compliance"),
      v.literal("strategic"),
      v.literal("reputational")
    )),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      return [];
    }

    if (args.category) {
      const allTemplates = await ctx.db
        .query("riskTemplates")
        .withIndex("by_category", (q) => q.eq("category", args.category!))
        .collect();
      
      // Filter to show public templates and user's own templates
      return allTemplates.filter(template => 
        template.isPublic || template.createdBy === userId
      );
    }

    const allTemplates = await ctx.db.query("riskTemplates").collect();

    // Filter to show public templates and user's own templates
    return allTemplates.filter(template => 
      template.isPublic || template.createdBy === userId
    );
  },
});

export const getUserRiskTemplates = query({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      return [];
    }

    return await ctx.db
      .query("riskTemplates")
      .withIndex("by_created_by", (q) => q.eq("createdBy", userId))
      .collect();
  },
});

export const updateRiskTemplate = mutation({
  args: {
    templateId: v.id("riskTemplates"),
    name: v.optional(v.string()),
    description: v.optional(v.string()),
    category: v.optional(v.union(
      v.literal("financial"),
      v.literal("operational"),
      v.literal("compliance"),
      v.literal("strategic"),
      v.literal("reputational")
    )),
    severity: v.optional(v.union(
      v.literal("low"),
      v.literal("medium"),
      v.literal("high"),
      v.literal("critical")
    )),
    auditProcedures: v.optional(v.array(v.string())),
    requiredEvidence: v.optional(v.array(v.string())),
    isPublic: v.optional(v.boolean()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    const template = await ctx.db.get(args.templateId);
    if (!template || template.createdBy !== userId) {
      throw new Error("Template not found or access denied");
    }

    const updates: any = {};
    if (args.name !== undefined) updates.name = args.name;
    if (args.description !== undefined) updates.description = args.description;
    if (args.category !== undefined) updates.category = args.category;
    if (args.severity !== undefined) updates.severity = args.severity;
    if (args.auditProcedures !== undefined) updates.auditProcedures = args.auditProcedures;
    if (args.requiredEvidence !== undefined) updates.requiredEvidence = args.requiredEvidence;
    if (args.isPublic !== undefined) updates.isPublic = args.isPublic;

    await ctx.db.patch(args.templateId, updates);
  },
});

export const deleteRiskTemplate = mutation({
  args: { templateId: v.id("riskTemplates") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    const template = await ctx.db.get(args.templateId);
    if (!template || template.createdBy !== userId) {
      throw new Error("Template not found or access denied");
    }

    await ctx.db.delete(args.templateId);
  },
});
