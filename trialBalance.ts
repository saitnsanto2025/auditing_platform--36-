import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";

export const getEntries = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const entries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    return entries;
  },
});

export const addEntry = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    accountCode: v.optional(v.string()),
    accountName: v.string(),
    debitAmount: v.optional(v.number()),
    creditAmount: v.optional(v.number()),
    adjustmentDebit: v.optional(v.number()),
    adjustmentCredit: v.optional(v.number()),
    lineItem: v.optional(v.string()),
    notes: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    const entryId = await ctx.db.insert("trialBalanceEntries", {
      auditProjectId: args.auditProjectId,
      accountCode: args.accountCode,
      accountName: args.accountName,
      debitAmount: args.debitAmount,
      creditAmount: args.creditAmount,
      adjustmentDebit: args.adjustmentDebit,
      adjustmentCredit: args.adjustmentCredit,
      lineItem: args.lineItem,
      notes: args.notes,
      createdBy: userId,
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
    });

    return entryId;
  },
});

export const updateEntry = mutation({
  args: {
    entryId: v.id("trialBalanceEntries"),
    accountCode: v.optional(v.string()),
    accountName: v.string(),
    debitAmount: v.optional(v.number()),
    creditAmount: v.optional(v.number()),
    adjustmentDebit: v.optional(v.number()),
    adjustmentCredit: v.optional(v.number()),
    lineItem: v.optional(v.string()),
    notes: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    await ctx.db.patch(args.entryId, {
      accountCode: args.accountCode,
      accountName: args.accountName,
      debitAmount: args.debitAmount,
      creditAmount: args.creditAmount,
      adjustmentDebit: args.adjustmentDebit,
      adjustmentCredit: args.adjustmentCredit,
      lineItem: args.lineItem,
      notes: args.notes,
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
    });
  },
});

export const deleteEntry = mutation({
  args: { entryId: v.id("trialBalanceEntries") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    await ctx.db.delete(args.entryId);
  },
});

export const importFromCSV = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    entries: v.array(v.object({
      accountCode: v.optional(v.string()),
      accountName: v.string(),
      debitAmount: v.optional(v.number()),
      creditAmount: v.optional(v.number()),
      adjustmentDebit: v.optional(v.number()),
      adjustmentCredit: v.optional(v.number()),
      lineItem: v.optional(v.string()),
      notes: v.optional(v.string()),
    })),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Must be logged in");
    }

    const entryIds = [];
    for (const entry of args.entries) {
      const entryId = await ctx.db.insert("trialBalanceEntries", {
        auditProjectId: args.auditProjectId,
        accountCode: entry.accountCode,
        accountName: entry.accountName,
        debitAmount: entry.debitAmount,
        creditAmount: entry.creditAmount,
        adjustmentDebit: entry.adjustmentDebit,
        adjustmentCredit: entry.adjustmentCredit,
        lineItem: entry.lineItem,
        notes: entry.notes,
        createdBy: userId,
        lastModifiedBy: userId,
        lastModifiedAt: Date.now(),
      });
      entryIds.push(entryId);
    }

    return entryIds;
  },
});

// Update prior year balance for a single entry
export const updatePriorYearBalance = mutation({
  args: {
    entryId: v.id("trialBalanceEntries"),
    priorYearBalance: v.optional(v.number()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    await ctx.db.patch(args.entryId, {
      priorYearBalance: args.priorYearBalance,
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
    });
  },
});

// Bulk update prior year balances (from import)
export const bulkUpdatePriorYearBalances = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    // Array of { accountCode?, accountName, priorYearBalance }
    priorYearData: v.array(v.object({
      accountCode: v.optional(v.string()),
      accountName: v.string(),
      priorYearBalance: v.optional(v.number()),
    })),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const entries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    let matched = 0;

    for (const pyEntry of args.priorYearData) {
      // Match by account code first, then by normalized account name
      const normalize = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, "");

      const found = entries.find((e) => {
        if (pyEntry.accountCode && e.accountCode) {
          return e.accountCode.trim() === pyEntry.accountCode.trim();
        }
        return normalize(e.accountName) === normalize(pyEntry.accountName);
      });

      if (found) {
        await ctx.db.patch(found._id, {
          priorYearBalance: pyEntry.priorYearBalance,
          lastModifiedBy: userId,
          lastModifiedAt: Date.now(),
        });
        matched++;
      }
    }

    return { matched, total: args.priorYearData.length };
  },
});