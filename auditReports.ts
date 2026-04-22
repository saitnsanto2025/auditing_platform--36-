import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";

export const generateProfitLossReport = query({
  args: { 
    auditProjectId: v.id("auditProjects"),
    reportYear: v.string(),
    comparisonYear: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const trialBalanceEntries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) throw new Error("Project not found");

    const classifyEntry = (entry: (typeof trialBalanceEntries)[number]) => {
      const lineItem = String((entry as any).lineItem || "").toLowerCase().trim();
      const accountType = String((entry as any).accountType || "").toLowerCase().trim();
      const name = entry.accountName.toLowerCase();

      // lineItem-based classification (from the dropdown)
      if (lineItem.includes("revenue")) return "revenue";
      if (lineItem.includes("direct cost")) return "operating_expense";
      if (lineItem.includes("operating expense")) return "administrative_expense";
      if (lineItem.includes("administrative")) return "administrative_expense";
      if (lineItem.includes("financial cost")) return "finance_expense";
      if (lineItem.includes("fixed assets") || lineItem.includes("current assets")) return "asset";
      if (lineItem.includes("fixed liabilities") || lineItem.includes("current liabilities")) return "liability";

      // accountType-based classification (from reclassify)
      if (accountType === "revenue") return "revenue";
      if (accountType === "operating_expense") return "administrative_expense";
      if (accountType === "administrative_expense") return "administrative_expense";
      if (accountType === "finance_expense") return "finance_expense";
      if (accountType === "asset") return "asset";
      if (accountType === "liability") return "liability";

      // name-based fallback
      if (name.includes("revenue") || name.includes("sales") || name.includes("income")) return "revenue";
      if (name.includes("cost of goods") || name.includes("cogs") || name.includes("direct cost")) return "operating_expense";
      if (name.includes("interest expense") || name.includes("finance cost") || name.includes("bank charge") || name.includes("loan interest")) return "finance_expense";
      if (name.includes("expense") || name.includes("cost") || name.includes("fee") || name.includes("salary") || name.includes("wage") || name.includes("depreciation")) return "administrative_expense";

      return null;
    };

    const revenue = trialBalanceEntries.filter(e => classifyEntry(e) === "revenue");
    const operatingExpenses = trialBalanceEntries.filter(e => classifyEntry(e) === "operating_expense");
    const administrativeExpenses = trialBalanceEntries.filter(e => classifyEntry(e) === "administrative_expense");
    const financeExpenses = trialBalanceEntries.filter(e => classifyEntry(e) === "finance_expense");

    const calculateTotal = (entries: typeof trialBalanceEntries) => {
      return entries.reduce((total, entry) => {
        const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
        const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
        return total + (credit - debit);
      }, 0);
    };

    const calculateExpenseTotal = (entries: typeof trialBalanceEntries) => {
      return entries.reduce((total, entry) => {
        const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
        const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
        return total + (debit - credit);
      }, 0);
    };

    const totalRevenue = calculateTotal(revenue);
    const totalOperatingExpenses = calculateExpenseTotal(operatingExpenses);
    const totalAdminExpenses = calculateExpenseTotal(administrativeExpenses);
    const totalFinanceExpenses = calculateExpenseTotal(financeExpenses);

    const grossProfit = totalRevenue - totalOperatingExpenses;
    const operatingProfit = grossProfit - totalAdminExpenses;
    const profitBeforeTax = operatingProfit - totalFinanceExpenses;
    const taxExpense = profitBeforeTax > 0 ? profitBeforeTax * 0.25 : 0;
    const netProfit = profitBeforeTax - taxExpense;

    return {
      projectName: project.name,
      clientName: project.clientName,
      reportYear: args.reportYear,
      comparisonYear: args.comparisonYear,
      revenue: {
        total: totalRevenue,
        accounts: revenue.map(entry => ({
          id: entry._id,
          name: entry.accountName,
          amount: calculateTotal([entry]),
          originalAmount: calculateTotal([entry])
        }))
      },
      operatingExpenses: {
        total: totalOperatingExpenses,
        accounts: operatingExpenses.map(entry => ({
          id: entry._id,
          name: entry.accountName,
          amount: calculateExpenseTotal([entry]),
          originalAmount: calculateExpenseTotal([entry])
        }))
      },
      administrativeExpenses: {
        total: totalAdminExpenses,
        accounts: administrativeExpenses.map(entry => ({
          id: entry._id,
          name: entry.accountName,
          amount: calculateExpenseTotal([entry]),
          originalAmount: calculateExpenseTotal([entry])
        }))
      },
      financeExpenses: {
        total: totalFinanceExpenses,
        accounts: financeExpenses.map(entry => ({
          id: entry._id,
          name: entry.accountName,
          amount: calculateExpenseTotal([entry]),
          originalAmount: calculateExpenseTotal([entry])
        }))
      },
      grossProfit,
      operatingProfit,
      profitBeforeTax,
      taxExpense,
      netProfit,
      generatedAt: Date.now(),
      generatedBy: userId
    };
  },
});

export const updateProfitLossAdjustment = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    accountId: v.id("trialBalanceEntries"),
    adjustmentAmount: v.number(),
    adjustmentType: v.union(v.literal("debit"), v.literal("credit")),
    notes: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const entry = await ctx.db.get(args.accountId);
    if (!entry) throw new Error("Account not found");
    if (entry.auditProjectId !== args.auditProjectId) throw new Error("Account does not belong to this project");

    const updates: any = { lastModifiedBy: userId, lastModifiedAt: Date.now() };
    if (args.adjustmentType === "debit") {
      updates.adjustmentDebit = args.adjustmentAmount;
    } else {
      updates.adjustmentCredit = args.adjustmentAmount;
    }
    if (args.notes) updates.notes = args.notes;

    await ctx.db.patch(args.accountId, updates);

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "Updated P&L adjustment",
      entityType: "trialBalanceEntry",
      entityId: args.accountId,
      details: `Adjusted ${entry.accountName}: ${args.adjustmentType} ${args.adjustmentAmount}`,
      timestamp: Date.now(),
    });

    return args.accountId;
  },
});

export const reclassifyAccount = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    accountId: v.id("trialBalanceEntries"),
    newAccountType: v.union(
      v.literal("administrative_expense"),
      v.literal("operating_expense"),
      v.literal("asset"),
      v.literal("liability"),
      v.literal("equity"),
      v.literal("revenue")
    ),
    notes: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const entry = await ctx.db.get(args.accountId);
    if (!entry) throw new Error("Account not found");
    if (entry.auditProjectId !== args.auditProjectId) throw new Error("Account does not belong to this project");

    const oldType = (entry as any).accountType;

    await ctx.db.patch(args.accountId, {
      accountType: args.newAccountType,
      lastModifiedBy: userId,
      lastModifiedAt: Date.now(),
      notes: args.notes || entry.notes,
    } as any);

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "Reclassified account",
      entityType: "trialBalanceEntry",
      entityId: args.accountId,
      details: `Reclassified ${entry.accountName} from ${oldType} to ${args.newAccountType}`,
      timestamp: Date.now(),
    });

    return args.accountId;
  },
});

export const generateWorkingTrialBalance = query({
  args: { 
    auditProjectId: v.id("auditProjects"),
    fiscalYearEnd: v.string(),
    fundNumber: v.optional(v.string()),
    fundType: v.optional(v.string()),
    fundName: v.optional(v.string()),
    preparedBy: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const trialBalanceEntries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) throw new Error("Project not found");

    const processedEntries = trialBalanceEntries.map(entry => {
      const unadjustedDebit = entry.debitAmount || 0;
      const unadjustedCredit = entry.creditAmount || 0;
      const adjustmentDebit = entry.adjustmentDebit || 0;
      const adjustmentCredit = entry.adjustmentCredit || 0;
      const adjustedDebit = unadjustedDebit + adjustmentDebit;
      const adjustedCredit = unadjustedCredit + adjustmentCredit;

      return {
        accountName: entry.accountName,
        accountCode: (entry as any).accountCode || '',
        accountType: (entry as any).accountType,
        lineItem: (entry as any).lineItem || '',
        unadjustedBalance: unadjustedDebit - unadjustedCredit,
        unadjustedDebit,
        unadjustedCredit,
        accrualJournalNumber: (entry as any).accrualJournalNumber || '',
        accrualAmount: (entry as any).accrualAmount || 0,
        adjustingJournalNumber: (entry as any).adjustingJournalNumber || '',
        adjustmentAmount: adjustmentDebit - adjustmentCredit,
        adjustmentDebit,
        adjustmentCredit,
        adjustedBalance: adjustedDebit - adjustedCredit,
        adjustedDebit,
        adjustedCredit,
        priorYearBalance: (entry as any).priorYearBalance || 0,
        notes: entry.notes || '',
        _id: entry._id
      };
    });

    const sortedEntries = processedEntries.sort((a, b) => {
      if (a.accountType !== b.accountType) {
        const typeOrder = ['asset', 'liability', 'equity', 'revenue', 'operating_expense', 'administrative_expense'];
        return (a.accountType ? typeOrder.indexOf(a.accountType) : -1) - 
               (b.accountType ? typeOrder.indexOf(b.accountType) : -1);
      }
      return a.accountName.localeCompare(b.accountName);
    });

    return {
      projectName: project.name,
      clientName: project.clientName,
      fiscalYearEnd: args.fiscalYearEnd,
      fundNumber: args.fundNumber || 'XXXX',
      fundType: args.fundType || 'GENERAL',
      fundName: args.fundName || project.clientName.toUpperCase(),
      preparedBy: args.preparedBy || 'AUDITOR',
      entries: sortedEntries,
      generatedAt: Date.now(),
      generatedBy: userId
    };
  },
});

export const generateBalanceSheetReport = query({
  args: { 
    auditProjectId: v.id("auditProjects"),
    reportDate: v.string(),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const trialBalanceEntries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) throw new Error("Project not found");

    const classifyBalanceSheetType = (entry: (typeof trialBalanceEntries)[number]) => {
      const explicitType = (entry as any).accountType as string | undefined;
      if (explicitType === "asset" || explicitType === "liability" || explicitType === "equity") {
        return explicitType;
      }

      const lineItem = String((entry as any).lineItem || "").toLowerCase();
      if (lineItem.includes("asset")) return "asset";
      if (lineItem.includes("liability")) return "liability";
      if (lineItem.includes("equity") || lineItem.includes("capital")) return "equity";

      const name = entry.accountName.toLowerCase();
      const assetHints = [
        "cash", "bank", "receivable", "inventory", "prepaid", "deposit",
        "equipment", "property", "plant", "vehicle", "investment", "asset"
      ];
      const liabilityHints = [
        "payable", "accrued", "loan", "debt", "overdraft", "tax payable",
        "liability", "provision"
      ];
      const equityHints = [
        "equity", "capital", "retained", "surplus", "reserve", "drawing"
      ];

      if (assetHints.some((hint) => name.includes(hint))) return "asset";
      if (liabilityHints.some((hint) => name.includes(hint))) return "liability";
      if (equityHints.some((hint) => name.includes(hint))) return "equity";

      return null;
    };

    const typedEntries = trialBalanceEntries
      .map((entry) => ({ entry, balanceType: classifyBalanceSheetType(entry) }))
      .filter((row): row is { entry: (typeof trialBalanceEntries)[number]; balanceType: "asset" | "liability" | "equity" } =>
        row.balanceType === "asset" || row.balanceType === "liability" || row.balanceType === "equity"
      );

    const assets = typedEntries
      .filter((row) => row.balanceType === "asset")
      .map((row) => row.entry);
    const liabilities = typedEntries
      .filter((row) => row.balanceType === "liability")
      .map((row) => row.entry);
    const equity = typedEntries
      .filter((row) => row.balanceType === "equity")
      .map((row) => row.entry);

    const calcTotal = (entries: typeof trialBalanceEntries, isAsset = true) =>
      entries.reduce((total, entry) => {
        const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
        const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
        return total + (isAsset ? (debit - credit) : (credit - debit));
      }, 0);

    const calcDebitTotal = (entries: typeof trialBalanceEntries) =>
      entries.reduce((total, entry) => total + (entry.debitAmount || 0) + (entry.adjustmentDebit || 0), 0);

    const calcCreditTotal = (entries: typeof trialBalanceEntries) =>
      entries.reduce((total, entry) => total + (entry.creditAmount || 0) + (entry.adjustmentCredit || 0), 0);

    const totalAssets = calcTotal(assets, true);
    const totalLiabilities = calcTotal(liabilities, false);
    const totalEquity = calcTotal(equity, false);

    return {
      projectName: project.name,
      clientName: project.clientName,
      reportDate: args.reportDate,
      assets: {
        total: totalAssets,
        debitTotal: calcDebitTotal(assets),
        creditTotal: calcCreditTotal(assets),
        accounts: assets.map(entry => ({
          name: entry.accountName,
          debit: (entry.debitAmount || 0) + (entry.adjustmentDebit || 0),
          credit: (entry.creditAmount || 0) + (entry.adjustmentCredit || 0),
          amount: calcTotal([entry], true)
        }))
      },
      liabilities: {
        total: totalLiabilities,
        debitTotal: calcDebitTotal(liabilities),
        creditTotal: calcCreditTotal(liabilities),
        accounts: liabilities.map(entry => ({
          name: entry.accountName,
          debit: (entry.debitAmount || 0) + (entry.adjustmentDebit || 0),
          credit: (entry.creditAmount || 0) + (entry.adjustmentCredit || 0),
          amount: calcTotal([entry], false)
        }))
      },
      equity: {
        total: totalEquity,
        debitTotal: calcDebitTotal(equity),
        creditTotal: calcCreditTotal(equity),
        accounts: equity.map(entry => ({
          name: entry.accountName,
          debit: (entry.debitAmount || 0) + (entry.adjustmentDebit || 0),
          credit: (entry.creditAmount || 0) + (entry.adjustmentCredit || 0),
          amount: calcTotal([entry], false)
        }))
      },
      totalLiabilitiesAndEquity: totalLiabilities + totalEquity,
      isBalanced: Math.abs(totalAssets - (totalLiabilities + totalEquity)) < 0.01,
      generatedAt: Date.now(),
      generatedBy: userId
    };
  },
});

export const generateStatementOfEquity = query({
  args: { 
    auditProjectId: v.id("auditProjects"),
    reportYear: v.string(),
    reportDate: v.string(),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const trialBalanceEntries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) throw new Error("Project not found");

    // Filter equity accounts and categorize them
    const equityAccounts = trialBalanceEntries.filter(entry => 
      (entry as any).accountType === "equity" ||
      entry.accountName.toLowerCase().includes("capital") ||
      entry.accountName.toLowerCase().includes("retained") ||
      entry.accountName.toLowerCase().includes("equity") ||
      entry.accountName.toLowerCase().includes("surplus") ||
      entry.accountName.toLowerCase().includes("reserve")
    );

    // Filter operating expense accounts
    const operatingExpenseAccounts = trialBalanceEntries.filter(entry => 
      (entry as any).accountType === "operating_expense" ||
      entry.accountName.toLowerCase().includes("cost of goods") ||
      entry.accountName.toLowerCase().includes("cogs") ||
      entry.accountName.toLowerCase().includes("operating expense")
    );

    // Categorize equity accounts by class and sub-class
    const categorizeEquityAccount = (accountName: string) => {
      const name = accountName.toLowerCase();
      
      if (name.includes("share") || name.includes("stock") || name.includes("paid-in")) {
        return {
          class: "Share Capital",
          subClass: name.includes("preferred") ? "Preferred Stock" : 
                   name.includes("common") ? "Common Stock" : 
                   name.includes("paid-in") ? "Additional Paid-in Capital" : "Share Capital"
        };
      } else if (name.includes("retained") || name.includes("earnings")) {
        return {
          class: "Retained Earnings",
          subClass: name.includes("beginning") ? "Beginning Balance" : 
                   name.includes("current") ? "Current Year Earnings" : "Retained Earnings"
        };
      } else if (name.includes("reserve") || name.includes("surplus")) {
        return {
          class: "Reserves",
          subClass: name.includes("legal") ? "Legal Reserve" : 
                   name.includes("general") ? "General Reserve" : "Other Reserves"
        };
      } else if (name.includes("treasury")) {
        return {
          class: "Treasury Stock",
          subClass: "Treasury Shares"
        };
      } else if (name.includes("dividend")) {
        return {
          class: "Dividends",
          subClass: "Dividends Declared"
        };
      } else {
        return {
          class: "Other Equity",
          subClass: "Miscellaneous"
        };
      }
    };

    // Categorize operating expense accounts
    const categorizeOperatingExpenseAccount = (accountName: string) => {
      const name = accountName.toLowerCase();
      
      if (name.includes("cost of goods") || name.includes("cogs")) {
        return { class: "Cost of Goods Sold", subClass: "COGS" };
      } else if (name.includes("salary") || name.includes("wage")) {
        return { class: "Personnel Costs", subClass: "Salaries & Wages" };
      } else if (name.includes("rent") || name.includes("utilities")) {
        return { class: "Facility Costs", subClass: "Rent & Utilities" };
      } else if (name.includes("depreciation")) {
        return { class: "Non-Cash Expenses", subClass: "Depreciation" };
      } else {
        return { class: "Other Operating Expenses", subClass: "Miscellaneous" };
      }
    };

    const processedEquityEntries = equityAccounts.map((entry, index) => {
      const unadjustedDebit = entry.debitAmount || 0;
      const unadjustedCredit = entry.creditAmount || 0;
      const adjustmentDebit = entry.adjustmentDebit || 0;
      const adjustmentCredit = entry.adjustmentCredit || 0;
      const auditedDebit = unadjustedDebit + adjustmentDebit;
      const auditedCredit = unadjustedCredit + adjustmentCredit;
      
      const { class: equityClass, subClass } = categorizeEquityAccount(entry.accountName);
      
      return {
        id: entry._id,
        accountName: entry.accountName,
        class: equityClass,
        subClass: subClass,
        unadjustedTB: unadjustedCredit - unadjustedDebit, // Equity normal balance is credit
        refNumber1: (entry as any).adjustingJournalNumber || `AJE-${String(index + 1).padStart(3, '0')}`,
        adjustmentDebit: adjustmentDebit,
        adjustmentCredit: adjustmentCredit,
        refNumber2: (entry as any).accrualJournalNumber || `REF-${String(index + 1).padStart(3, '0')}`,
        auditedTB: auditedCredit - auditedDebit,
        notes: entry.notes || ''
      };
    });

    // Process operating expense entries
    const processedOperatingExpenseEntries = operatingExpenseAccounts.map((entry) => {
      const unadjustedDebit = entry.debitAmount || 0;
      const unadjustedCredit = entry.creditAmount || 0;
      const adjustmentDebit = entry.adjustmentDebit || 0;
      const adjustmentCredit = entry.adjustmentCredit || 0;
      const auditedDebit = unadjustedDebit + adjustmentDebit;
      const auditedCredit = unadjustedCredit + adjustmentCredit;
      
      const { class: expenseClass, subClass } = categorizeOperatingExpenseAccount(entry.accountName);
      
      return {
        id: entry._id,
        accountName: entry.accountName,
        class: expenseClass,
        subClass: subClass,
        unadjustedTB: unadjustedDebit - unadjustedCredit,
        auditedTB: auditedDebit - auditedCredit,
        notes: entry.notes || ''
      };
    });

    // Group by class for summary
    const equityByClass = processedEquityEntries.reduce((acc, entry) => {
      if (!acc[entry.class]) {
        acc[entry.class] = {
          class: entry.class,
          entries: [],
          totalUnadjusted: 0,
          totalAudited: 0
        };
      }
      acc[entry.class].entries.push(entry);
      acc[entry.class].totalUnadjusted += entry.unadjustedTB;
      acc[entry.class].totalAudited += entry.auditedTB;
      return acc;
    }, {} as Record<string, any>);

    // Group operating expenses by class
    const operatingExpensesByClass = processedOperatingExpenseEntries.reduce((acc, entry) => {
      if (!acc[entry.class]) {
        acc[entry.class] = { class: entry.class, entries: [], totalUnadjusted: 0, totalAudited: 0 };
      }
      acc[entry.class].entries.push(entry);
      acc[entry.class].totalUnadjusted += entry.unadjustedTB;
      acc[entry.class].totalAudited += entry.auditedTB;
      return acc;
    }, {} as Record<string, any>);

    const totalUnadjustedEquity = processedEquityEntries.reduce((total, entry) => total + entry.unadjustedTB, 0);
    const totalAuditedEquity = processedEquityEntries.reduce((total, entry) => total + entry.auditedTB, 0);
    const totalUnadjustedOperatingExpenses = processedOperatingExpenseEntries.reduce((total, entry) => total + entry.unadjustedTB, 0);
    const totalAuditedOperatingExpenses = processedOperatingExpenseEntries.reduce((total, entry) => total + entry.auditedTB, 0);

    return {
      projectName: project.name,
      clientName: project.clientName,
      reportYear: args.reportYear,
      reportDate: args.reportDate,
      equityEntries: processedEquityEntries,
      equityByClass: Object.values(equityByClass),
      operatingExpenseEntries: processedOperatingExpenseEntries,
      operatingExpensesByClass: Object.values(operatingExpensesByClass),
      totalUnadjustedEquity,
      totalAuditedEquity,
      totalUnadjustedOperatingExpenses,
      totalAuditedOperatingExpenses,
      netChange: totalAuditedEquity - totalUnadjustedEquity,
      generatedAt: Date.now(),
      generatedBy: userId
    };
  },
});

export const generateCashFlowReport = query({
  args: { 
    auditProjectId: v.id("auditProjects"),
    reportYear: v.string(),
    comparisonYear: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const trialBalanceEntries = await ctx.db
      .query("trialBalanceEntries")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) throw new Error("Project not found");

    const revenue = trialBalanceEntries.filter(entry => 
      (entry as any).accountType === "revenue" || 
      entry.accountName.toLowerCase().includes("revenue") ||
      entry.accountName.toLowerCase().includes("sales") ||
      entry.accountName.toLowerCase().includes("income")
    );

    const expenses = trialBalanceEntries.filter(entry => 
      (entry as any).accountType === "operating_expense" ||
      (entry as any).accountType === "administrative_expense" ||
      entry.accountName.toLowerCase().includes("expense") ||
      entry.accountName.toLowerCase().includes("cost")
    );

    const calcTotal = (entries: typeof trialBalanceEntries, isRevenue = false) =>
      entries.reduce((total, entry) => {
        const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
        const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
        return total + (isRevenue ? (credit - debit) : (debit - credit));
      }, 0);

    const netProfit = calcTotal(revenue, true) - calcTotal(expenses, false);

    const operatingActivities = trialBalanceEntries.filter(entry => 
      entry.accountName.toLowerCase().includes("receivable") ||
      entry.accountName.toLowerCase().includes("payable") ||
      entry.accountName.toLowerCase().includes("inventory") ||
      entry.accountName.toLowerCase().includes("prepaid") ||
      entry.accountName.toLowerCase().includes("accrued")
    );

    const investingActivities = trialBalanceEntries.filter(entry => 
      entry.accountName.toLowerCase().includes("equipment") ||
      entry.accountName.toLowerCase().includes("property") ||
      entry.accountName.toLowerCase().includes("investment") ||
      (entry.accountName.toLowerCase().includes("asset") && 
       !entry.accountName.toLowerCase().includes("current"))
    );

    const financingActivities = trialBalanceEntries.filter(entry => 
      entry.accountName.toLowerCase().includes("loan") ||
      entry.accountName.toLowerCase().includes("debt") ||
      entry.accountName.toLowerCase().includes("capital") ||
      entry.accountName.toLowerCase().includes("dividend") ||
      entry.accountName.toLowerCase().includes("equity")
    );

    const operatingCashFlow = netProfit + operatingActivities.reduce((total, entry) => {
      const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
      const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
      return total + ((entry as any).accountType === "liability" 
        ? (credit - debit) 
        : (debit - credit) * -1);
    }, 0);

    const investingCashFlow = investingActivities.reduce((total, entry) => {
      const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
      const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
      return total - (debit - credit);
    }, 0);

    const financingCashFlow = financingActivities.reduce((total, entry) => {
      const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
      const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
      return total + (credit - debit);
    }, 0);

    const netCashFlow = operatingCashFlow + investingCashFlow + financingCashFlow;

    const cashAccounts = trialBalanceEntries.filter(entry => 
      entry.accountName.toLowerCase().includes("cash") ||
      entry.accountName.toLowerCase().includes("bank") ||
      entry.accountName.toLowerCase().includes("checking") ||
      entry.accountName.toLowerCase().includes("savings")
    );

    const endingCash = cashAccounts.reduce((total, entry) => {
      const debit = (entry.debitAmount || 0) + (entry.adjustmentDebit || 0);
      const credit = (entry.creditAmount || 0) + (entry.adjustmentCredit || 0);
      return total + (debit - credit);
    }, 0);

    return {
      projectName: project.name,
      clientName: project.clientName,
      reportYear: args.reportYear,
      comparisonYear: args.comparisonYear,
      operatingActivities: {
        netProfit,
        adjustments: operatingActivities.map(entry => ({
          name: entry.accountName,
          amount: (entry as any).accountType === "liability"
            ? ((entry.creditAmount || 0) + (entry.adjustmentCredit || 0)) - ((entry.debitAmount || 0) + (entry.adjustmentDebit || 0))
            : (((entry.debitAmount || 0) + (entry.adjustmentDebit || 0)) - ((entry.creditAmount || 0) + (entry.adjustmentCredit || 0))) * -1
        })),
        total: operatingCashFlow
      },
      investingActivities: {
        activities: investingActivities.map(entry => ({
          name: entry.accountName,
          amount: -((entry.debitAmount || 0) + (entry.adjustmentDebit || 0) - (entry.creditAmount || 0) - (entry.adjustmentCredit || 0))
        })),
        total: investingCashFlow
      },
      financingActivities: {
        activities: financingActivities.map(entry => ({
          name: entry.accountName,
          amount: (entry.creditAmount || 0) + (entry.adjustmentCredit || 0) - (entry.debitAmount || 0) - (entry.adjustmentDebit || 0)
        })),
        total: financingCashFlow
      },
      netCashFlow,
      beginningCash: endingCash - netCashFlow,
      endingCash,
      generatedAt: Date.now(),
      generatedBy: userId
    };
  },
});

export const generateAuditSummaryReport = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const project = await ctx.db.get(args.auditProjectId);
    if (!project) throw new Error("Project not found");

    const planning = await ctx.db
      .query("auditPlanning")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .first();

    const brainstormingSessions = await ctx.db
      .query("brainstormingSessions")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const riskConfirmations = await ctx.db
      .query("riskConfirmations")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    const documents = await ctx.db
      .query("auditDocuments")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();

    return {
      projectName: project.name,
      clientName: project.clientName,
      auditPeriod: project.auditPeriod,
      projectStatus: project.status,
      summary: {
        totalRisksIdentified: planning?.identifiedRisks?.length || 0,
        totalRisksConfirmed: riskConfirmations.filter(r => r.confirmationStatus === "confirmed").length,
        totalRisksPending: riskConfirmations.filter(r => r.confirmationStatus === "pending").length,
        totalDocuments: documents.length,
        completedBrainstormingSessions: brainstormingSessions.filter(s => s.sessionStatus === "completed").length,
        totalSelectedRisks: brainstormingSessions.reduce((total, s) => total + (s.selectedRisks?.length || 0), 0)
      },
      identifiedRisks: planning?.identifiedRisks || [],
      riskConfirmations: riskConfirmations.map(rc => ({
        risk: rc.riskDescription,
        status: rc.confirmationStatus,
        conclusion: rc.conclusion,
        completedAt: rc.completedAt
      })),
      documentsSummary: {
        byStep: documents.reduce((acc, doc) => {
          acc[doc.step] = (acc[doc.step] || 0) + 1;
          return acc;
        }, {} as Record<string, number>),
        totalSize: documents.reduce((total, doc) => total + doc.fileSize, 0)
      },
      generatedAt: Date.now(),
      generatedBy: userId
    };
  },
});

// ─── saveReport and getReports use savedFinancialReports table ───────────────

export const saveReport = mutation({
  args: {
    auditProjectId: v.id("auditProjects"),
    reportType: v.union(
      v.literal("profit_loss"),
      v.literal("balance_sheet"),
      v.literal("cash_flow"),
      v.literal("working_trial_balance"),
      v.literal("audit_summary"),
      v.literal("statement_of_equity"),
      v.literal("custom")
    ),
    reportData: v.any(),
    reportName: v.string(),
    notes: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Must be logged in");

    const reportId = await ctx.db.insert("savedFinancialReports", {
      auditProjectId: args.auditProjectId,
      reportType: args.reportType,
      reportName: args.reportName,
      reportData: args.reportData,
      notes: args.notes,
      createdBy: userId,
      createdAt: Date.now(),
    });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.auditProjectId,
      userId,
      action: "Generated report",
      entityType: "auditReport",
      entityId: reportId,
      details: `Generated ${args.reportType} report: ${args.reportName}`,
      timestamp: Date.now(),
    });

    return reportId;
  },
});

export const getReports = query({
  args: { auditProjectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    return await ctx.db
      .query("savedFinancialReports")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.auditProjectId))
      .collect();
  },
});