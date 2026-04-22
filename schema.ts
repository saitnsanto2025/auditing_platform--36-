import { defineSchema, defineTable } from "convex/server";
import { v } from "convex/values";
import { authTables } from "@convex-dev/auth/server";

const applicationTables = {
  // ── Organizations table ──
  organizations: defineTable({
    name: v.string(),
    description: v.optional(v.string()),
    createdBy: v.id("users"),
    createdAt: v.number(),
    isActive: v.optional(v.boolean()),
  }).index("by_created_by", ["createdBy"]),

  // ── Organization Members table ──
  organizationMembers: defineTable({
    organizationId: v.id("organizations"),
    userId: v.id("users"),
    role: v.union(
      v.literal("partner"),
      v.literal("admin"),
      v.literal("senior_auditor"),
      v.literal("manager"),
      v.literal("auditor")
    ),
    addedBy: v.id("users"),
    addedAt: v.number(),
    isActive: v.optional(v.boolean()),
  })
    .index("by_organization", ["organizationId"])
    .index("by_user", ["userId"])
    .index("by_organization_and_user", ["organizationId", "userId"]),

  // ── Invitations table ──
  invitations: defineTable({
    organizationId: v.id("organizations"),
    email: v.string(),
    role: v.union(
      v.literal("partner"),
      v.literal("admin"),
      v.literal("senior_auditor"),
      v.literal("manager"),
      v.literal("auditor")
    ),
    invitedBy: v.id("users"),
    token: v.string(),
    status: v.union(
      v.literal("pending"),
      v.literal("accepted"),
      v.literal("declined"),
      v.literal("cancelled"),
      v.literal("expired")
    ),
    expiresAt: v.number(),
    createdAt: v.number(),
    acceptedAt: v.optional(v.number()),
    declinedAt: v.optional(v.number()),
    cancelledAt: v.optional(v.number()),
  })
    .index("by_organization", ["organizationId"])
    .index("by_email", ["email"])
    .index("by_organization_and_email", ["organizationId", "email"])
    .index("by_token", ["token"]),

  auditProjects: defineTable({
    name: v.string(),
    clientName: v.string(),
    auditPeriod: v.string(),
    organizationId: v.optional(v.id("organizations")),
    status: v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("understanding"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("completed")
    ),
    createdBy: v.id("users"),
    description: v.optional(v.string()),
    dueDate: v.optional(v.number()),
    createdAt: v.optional(v.number()),
    collaborators: v.optional(v.array(v.id("users"))),
  })
    .index("by_created_by", ["createdBy"])
    .index("by_status", ["status"])
    .index("by_organization", ["organizationId"]),

  projectCollaborators: defineTable({
    projectId: v.id("auditProjects"),
    userId: v.id("users"),
    role: v.union(
      v.literal("partner"),
      v.literal("admin"),
      v.literal("senior_auditor"),
      v.literal("manager"),
      v.literal("auditor")
    ),
    addedBy: v.id("users"),
    permissions: v.array(v.string()),
    addedAt: v.optional(v.number()),
  })
    .index("by_project", ["projectId"])
    .index("by_user", ["userId"])
    .index("by_project_and_user", ["projectId", "userId"]),

  trialBalanceEntries: defineTable({
    auditProjectId: v.id("auditProjects"),
    accountCode: v.optional(v.string()),
    accountName: v.string(),
    accountType: v.optional(v.union(
      v.literal("administrative_expense"),
      v.literal("operating_expense"),
      v.literal("asset"),
      v.literal("liability"),
      v.literal("equity"),
      v.literal("revenue")
    )),
    debitAmount: v.optional(v.number()),
    creditAmount: v.optional(v.number()),
    adjustmentDebit: v.optional(v.number()),
    adjustmentCredit: v.optional(v.number()),
    accrualJournalNumber: v.optional(v.string()),
    accrualAmount: v.optional(v.number()),
    adjustingJournalNumber: v.optional(v.string()),
    priorYearBalance: v.optional(v.number()),
    lineItem: v.optional(v.string()),
    notes: v.optional(v.string()),
    createdBy: v.optional(v.id("users")),
    lastModifiedBy: v.optional(v.id("users")),
    lastModifiedAt: v.optional(v.number()),
  }).index("by_audit_project", ["auditProjectId"]),

  auditPlanning: defineTable({
    auditProjectId: v.id("auditProjects"),
    identifiedRisks: v.array(v.object({
      description: v.string(),
      category: v.string(),
      severity: v.string(),
      likelihood: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      impact: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      mitigationStrategy: v.optional(v.string()),
      riskId: v.optional(v.id("riskTemplates")),
      customRisk: v.optional(v.string()),
    })),
    availableResources: v.optional(v.string()),
    balanceSheetReferences: v.optional(v.array(v.string())),
    seniorInterviews: v.optional(v.array(v.object({
      seniorName: v.string(),
      position: v.string(),
      interviewDate: v.string(),
      informationObtained: v.string(),
      risksCovered: v.array(v.string()),
      interviewedBy: v.id("users"),
    }))),
    auditTimetable: v.optional(v.array(v.object({
      teamMember: v.string(),
      role: v.string(),
      startDate: v.string(),
      endDate: v.string(),
      responsibilities: v.string(),
      estimatedHours: v.optional(v.number()),
      userId: v.optional(v.id("users")),
    }))),
    requiredDocuments: v.optional(v.array(v.string())),
    obtainedDocuments: v.optional(v.array(v.string())),
    createdBy: v.id("users"),
    lastModifiedBy: v.optional(v.id("users")),
    lastModifiedAt: v.optional(v.number()),
  }).index("by_audit_project", ["auditProjectId"]),

  brainstormingSessions: defineTable({
    auditProjectId: v.id("auditProjects"),
    sessionDate: v.string(),
    participants: v.array(v.id("users")),
    auditManagerId: v.id("users"),
    reviewedRisks: v.array(v.string()),
    selectedRisks: v.array(v.object({
      risk: v.string(),
      priority: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
      assignedTo: v.optional(v.id("users")),
      assignedToName: v.optional(v.string()),
      estimatedHours: v.number(),
      auditApproach: v.optional(v.string()),
      notes: v.optional(v.string()),
    })),
    rejectedRisks: v.optional(v.array(v.object({
      risk: v.string(),
      reason: v.string(),
      rejectedBy: v.id("users"),
    }))),
    resourceAllocation: v.string(),
    notes: v.string(),
    sessionStatus: v.union(
      v.literal("planned"),
      v.literal("in_progress"),
      v.literal("completed")
    ),
    facilitatedBy: v.optional(v.id("users")),
  }).index("by_audit_project", ["auditProjectId"]),

  riskConfirmations: defineTable({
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
    reviewedBy: v.optional(v.id("users")),
    completedAt: v.optional(v.number()),
    supportingDocuments: v.array(v.id("_storage")),
    managerApproval: v.optional(v.object({
      approvedBy: v.id("users"),
      approvedAt: v.number(),
      comments: v.optional(v.string()),
    })),
    seniorAuditorApproval: v.optional(v.object({
      approvedBy: v.id("users"),
      approvedAt: v.number(),
      comments: v.optional(v.string()),
    })),
  })
    .index("by_audit_project", ["auditProjectId"])
    .index("by_assigned_to", ["assignedTo"]),

  auditDocuments: defineTable({
    auditProjectId: v.id("auditProjects"),
    documentName: v.string(),
    fileExtension: v.string(),
    fileSize: v.number(),
    storageId: v.id("_storage"),
    uploadedBy: v.id("users"),
    uploadedAt: v.number(),
    step: v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("understanding"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("general")
    ),
    documentType: v.optional(v.string()),
    relatedRisk: v.optional(v.string()),
    description: v.optional(v.string()),
    tags: v.optional(v.array(v.string())),
    isConfidential: v.optional(v.boolean()),
  })
    .index("by_audit_project", ["auditProjectId"])
    .index("by_step", ["step"])
    .index("by_uploaded_by", ["uploadedBy"]),

  // ── auditReports: legacy table — all fields optional to support mixed data ──
  auditReports: defineTable({
    auditProjectId: v.id("auditProjects"),
    // Legacy audit opinion fields
    auditorOpinion: v.optional(v.string()),
    keyFindings: v.optional(v.array(v.string())),
    materialMisstatements: v.optional(v.array(v.string())),
    significantRisks: v.optional(v.array(v.string())),
    auditScope: v.optional(v.string()),
    limitations: v.optional(v.string()),
    recommendations: v.optional(v.array(v.object({
      recommendation: v.string(),
      priority: v.union(v.literal("high"), v.literal("medium"), v.literal("low")),
      targetDate: v.optional(v.string()),
      responsibleParty: v.optional(v.string()),
    }))),
    reportDate: v.optional(v.string()),
    reportStatus: v.optional(v.union(
      v.literal("draft"),
      v.literal("review"),
      v.literal("final")
    )),
    preparedBy: v.optional(v.id("users")),
    reviewedBy: v.optional(v.id("users")),
    approvedBy: v.optional(v.id("users")),
    // Financial report fields (from old saveReport usage)
    reportType: v.optional(v.union(
      v.literal("profit_loss"),
      v.literal("balance_sheet"),
      v.literal("cash_flow"),
      v.literal("working_trial_balance"),
      v.literal("audit_summary"),
      v.literal("statement_of_equity"),
      v.literal("custom")
    )),
    reportName: v.optional(v.string()),
    reportData: v.optional(v.any()),
    notes: v.optional(v.string()),
    createdBy: v.optional(v.id("users")),
    createdAt: v.optional(v.number()),
  }).index("by_audit_project", ["auditProjectId"]),

  // ── savedFinancialReports: financial statements saved from ReportingStep ────
  savedFinancialReports: defineTable({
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
    reportName: v.string(),
    reportData: v.any(),
    notes: v.optional(v.string()),
    createdBy: v.id("users"),
    createdAt: v.number(),
  })
    .index("by_audit_project", ["auditProjectId"])
    .index("by_report_type", ["reportType"]),

  comparisonYearData: defineTable({
    auditProjectId: v.id("auditProjects"),
    comparisonYear: v.string(),
    comparisonData: v.any(),
    createdBy: v.id("users"),
    createdAt: v.number(),
    lastModifiedBy: v.optional(v.id("users")),
    lastModifiedAt: v.optional(v.number()),
  })
    .index("by_audit_project", ["auditProjectId"])
    .index("by_project_and_year", ["auditProjectId", "comparisonYear"]),

  riskTemplates: defineTable({
    name: v.optional(v.string()),
    description: v.string(),
    category: v.string(),
    severity: v.union(
      v.literal("low"),
      v.literal("medium"),
      v.literal("high"),
      v.literal("critical")
    ),
    likelihood: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
    impact: v.union(v.literal("low"), v.literal("medium"), v.literal("high")),
    mitigationStrategy: v.optional(v.string()),
    auditProcedures: v.optional(v.array(v.string())),
    requiredEvidence: v.optional(v.array(v.string())),
    isPublic: v.boolean(),
    organizationId: v.optional(v.id("organizations")),
    createdBy: v.id("users"),
  })
    .index("by_category", ["category"])
    .index("by_created_by", ["createdBy"])
    .index("by_organization", ["organizationId"]),

  activityLog: defineTable({
    auditProjectId: v.optional(v.id("auditProjects")),
    organizationId: v.optional(v.id("organizations")),
    userId: v.id("users"),
    action: v.string(),
    entityType: v.string(),
    entityId: v.optional(v.string()),
    details: v.string(),
    timestamp: v.number(),
  })
    .index("by_audit_project", ["auditProjectId"])
    .index("by_organization", ["organizationId"])
    .index("by_user", ["userId"]),

  // ── Per-user step progress ─────────────────────────────────────────────────
  // Each user navigates through project steps independently.
  // The project-level status field still exists but is only used as a
  // "furthest step reached" marker for reporting purposes.
  userProjectProgress: defineTable({
    projectId: v.id("auditProjects"),
    userId: v.id("users"),
    currentStep: v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("completed")
    ),
    updatedAt: v.number(),
  })
    .index("by_project", ["projectId"])
    .index("by_user", ["userId"])
    .index("by_project_and_user", ["projectId", "userId"]),

  documents: defineTable({
    auditProjectId: v.id("auditProjects"),
    documentName: v.string(),
    fileExtension: v.string(),
    fileSize: v.number(),
    storageId: v.id("_storage"),
    uploadedBy: v.id("users"),
    uploadedAt: v.number(),
    step: v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("understanding"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting")
    ),
    relatedRisk: v.optional(v.string()),
    description: v.optional(v.string()),
  })
    .index("by_audit_project", ["auditProjectId"])
    .index("by_step", ["step"])
    .index("by_uploaded_by", ["uploadedBy"]),
};

export default defineSchema({
  ...authTables,
  ...applicationTables,
});