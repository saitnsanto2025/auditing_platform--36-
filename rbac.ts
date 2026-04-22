import { query, mutation, internalQuery } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { Id } from "./_generated/dataModel";
import { internal, api } from "./_generated/api";

// Super admin email — has access to every organization and project
export const SUPER_ADMIN_EMAIL = "ephraimlichuma.w@gmail.com";

// Role hierarchy (higher number = higher privilege)
// partner > admin > manager > senior_auditor > auditor
export const ROLE_HIERARCHY = {
  auditor: 1,
  senior_auditor: 2,
  manager: 3,
  admin: 4,
  partner: 5,
} as const;

export type Role = keyof typeof ROLE_HIERARCHY;

// Permission constants
export const PERMISSIONS = {
  // Organization — only Partner & Admin can create
  CREATE_ORGANIZATION: "create_organization",
  VIEW_ALL_ORGANIZATIONS: "view_all_organizations",
  MANAGE_ORGANIZATION: "manage_organization",

  // Project — Partner, Admin, Senior Auditor can create
  CREATE_PROJECT: "create_project",
  VIEW_ALL_PROJECTS: "view_all_projects",  // Partner, Admin, Senior Auditor
  VIEW_PROJECT: "view_project",
  EDIT_PROJECT: "edit_project",
  DELETE_PROJECT: "delete_project",

  // Collaboration — Partner, Admin, Senior Auditor
  ADD_COLLABORATORS: "add_collaborators",
  REMOVE_COLLABORATORS: "remove_collaborators",

  // Documents — Auditor CAN upload but CANNOT delete
  UPLOAD_DOCUMENTS: "upload_documents",
  DELETE_DOCUMENTS: "delete_documents",        // Manager and above
  VIEW_CONFIDENTIAL_DOCUMENTS: "view_confidential_documents",

  // Trial Balance — ALL roles can create/edit
  CREATE_TRIAL_BALANCE: "create_trial_balance",
  EDIT_TRIAL_BALANCE: "edit_trial_balance",

  // Audit Planning — Auditors VIEW ONLY; Manager+ can edit
  VIEW_PLANNING: "view_planning",
  EDIT_PLANNING: "edit_planning",              // Manager and above

  // Brainstorming — Auditors VIEW ONLY; Manager+ can edit
  VIEW_BRAINSTORMING: "view_brainstorming",
  EDIT_BRAINSTORMING: "edit_brainstorming",    // Manager and above

  // Risk Confirmation — Auditors cannot see/remove supporting documents
  VIEW_RISK_CONFIRMATION: "view_risk_confirmation",
  EDIT_RISK_CONFIRMATION: "edit_risk_confirmation",
  VIEW_SUPPORTING_DOCUMENTS: "view_supporting_documents",      // Auditor and above
  UPLOAD_SUPPORTING_DOCUMENTS: "upload_supporting_documents",  // Auditor and above
  REMOVE_SUPPORTING_DOCUMENTS: "remove_supporting_documents",  // Manager and above
  APPROVE_RISK_CONFIRMATION: "approve_risk_confirmation",      // Manager + Senior Auditor sign-off

  // Reporting
  CREATE_REPORTS: "create_reports",
  APPROVE_REPORTS: "approve_reports",          // Senior Auditor and above

  // Activity log
  VIEW_ACTIVITY_LOG: "view_activity_log",

  // Step navigation — all project members can move between steps
  NAVIGATE_STEPS: "navigate_steps",

  // Partner-specific
  TRANSFER_PARTNERSHIP: "transfer_partnership",

  // Role management — Partner (and Admin) can change a member's project role
  CHANGE_MEMBER_ROLE: "change_member_role",
} as const;

// Role-to-permissions mapping (hierarchical — higher roles are listed with ALL their permissions)
const ROLE_PERMISSIONS: Record<Role, string[]> = {
  // Auditor: can upload docs (not delete), view planning (not edit),
  // fill in risk confirmation but cannot see/remove supporting documents
  auditor: [
    PERMISSIONS.VIEW_PROJECT,
    PERMISSIONS.NAVIGATE_STEPS,
    PERMISSIONS.UPLOAD_DOCUMENTS,
    PERMISSIONS.CREATE_TRIAL_BALANCE,
    PERMISSIONS.EDIT_TRIAL_BALANCE,
    PERMISSIONS.VIEW_PLANNING,
    PERMISSIONS.VIEW_RISK_CONFIRMATION,
    PERMISSIONS.EDIT_RISK_CONFIRMATION,
    PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
    PERMISSIONS.UPLOAD_SUPPORTING_DOCUMENTS,
    PERMISSIONS.VIEW_BRAINSTORMING,
    // Note: auditors do NOT have EDIT_BRAINSTORMING — view only
  ],

  // Senior Auditor: can only see and work on projects they are explicitly added to.
  // No project creation; no team member management; no org-wide project visibility.
  senior_auditor: [
    PERMISSIONS.VIEW_PROJECT,
    PERMISSIONS.NAVIGATE_STEPS,
    PERMISSIONS.EDIT_PROJECT,
    PERMISSIONS.UPLOAD_DOCUMENTS,
    PERMISSIONS.DELETE_DOCUMENTS,
    PERMISSIONS.CREATE_TRIAL_BALANCE,
    PERMISSIONS.EDIT_TRIAL_BALANCE,
    PERMISSIONS.VIEW_PLANNING,
    PERMISSIONS.EDIT_PLANNING,
    PERMISSIONS.VIEW_BRAINSTORMING,
    PERMISSIONS.EDIT_BRAINSTORMING,
    PERMISSIONS.VIEW_RISK_CONFIRMATION,
    PERMISSIONS.EDIT_RISK_CONFIRMATION,
    PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
    PERMISSIONS.UPLOAD_SUPPORTING_DOCUMENTS,
    PERMISSIONS.REMOVE_SUPPORTING_DOCUMENTS,
    PERMISSIONS.APPROVE_RISK_CONFIRMATION,
    PERMISSIONS.CREATE_REPORTS,
    PERMISSIONS.VIEW_ACTIVITY_LOG,
  ],

  // Manager: can create projects and see only projects they created or were added to.
  // Can view confidential documents, approve reports, and change member roles.
  // No org-wide project visibility.
  manager: [
    PERMISSIONS.CREATE_PROJECT,
    PERMISSIONS.VIEW_PROJECT,
    PERMISSIONS.NAVIGATE_STEPS,
    PERMISSIONS.EDIT_PROJECT,
    PERMISSIONS.UPLOAD_DOCUMENTS,
    PERMISSIONS.DELETE_DOCUMENTS,
    PERMISSIONS.VIEW_CONFIDENTIAL_DOCUMENTS,
    PERMISSIONS.CREATE_TRIAL_BALANCE,
    PERMISSIONS.EDIT_TRIAL_BALANCE,
    PERMISSIONS.VIEW_PLANNING,
    PERMISSIONS.EDIT_PLANNING,
    PERMISSIONS.VIEW_BRAINSTORMING,
    PERMISSIONS.EDIT_BRAINSTORMING,
    PERMISSIONS.VIEW_RISK_CONFIRMATION,
    PERMISSIONS.EDIT_RISK_CONFIRMATION,
    PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
    PERMISSIONS.UPLOAD_SUPPORTING_DOCUMENTS,
    PERMISSIONS.REMOVE_SUPPORTING_DOCUMENTS,
    PERMISSIONS.APPROVE_RISK_CONFIRMATION,
    PERMISSIONS.CREATE_REPORTS,
    PERMISSIONS.APPROVE_REPORTS,
    PERMISSIONS.VIEW_ACTIVITY_LOG,
    PERMISSIONS.CHANGE_MEMBER_ROLE,
  ],

  // Admin: can create organizations AND projects; full org access
  admin: [
    PERMISSIONS.CREATE_ORGANIZATION,
    PERMISSIONS.NAVIGATE_STEPS,
    PERMISSIONS.VIEW_ALL_ORGANIZATIONS,
    PERMISSIONS.MANAGE_ORGANIZATION,
    PERMISSIONS.CREATE_PROJECT,
    PERMISSIONS.VIEW_ALL_PROJECTS,
    PERMISSIONS.VIEW_PROJECT,
    PERMISSIONS.EDIT_PROJECT,
    PERMISSIONS.DELETE_PROJECT,
    PERMISSIONS.ADD_COLLABORATORS,
    PERMISSIONS.REMOVE_COLLABORATORS,
    PERMISSIONS.UPLOAD_DOCUMENTS,
    PERMISSIONS.DELETE_DOCUMENTS,
    PERMISSIONS.VIEW_CONFIDENTIAL_DOCUMENTS,
    PERMISSIONS.CREATE_TRIAL_BALANCE,
    PERMISSIONS.EDIT_TRIAL_BALANCE,
    PERMISSIONS.VIEW_PLANNING,
    PERMISSIONS.EDIT_PLANNING,
    PERMISSIONS.VIEW_BRAINSTORMING,
    PERMISSIONS.EDIT_BRAINSTORMING,
    PERMISSIONS.VIEW_RISK_CONFIRMATION,
    PERMISSIONS.EDIT_RISK_CONFIRMATION,
    PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
    PERMISSIONS.UPLOAD_SUPPORTING_DOCUMENTS,
    PERMISSIONS.REMOVE_SUPPORTING_DOCUMENTS,
    PERMISSIONS.APPROVE_RISK_CONFIRMATION,
    PERMISSIONS.CREATE_REPORTS,
    PERMISSIONS.APPROVE_REPORTS,
    PERMISSIONS.VIEW_ACTIVITY_LOG,
    PERMISSIONS.CHANGE_MEMBER_ROLE,
  ],

  // Partner: highest role — up to 3 per project, can transfer partnership
  partner: [
    PERMISSIONS.CREATE_ORGANIZATION,
    PERMISSIONS.NAVIGATE_STEPS,
    PERMISSIONS.VIEW_ALL_ORGANIZATIONS,
    PERMISSIONS.MANAGE_ORGANIZATION,
    PERMISSIONS.CREATE_PROJECT,
    PERMISSIONS.VIEW_ALL_PROJECTS,
    PERMISSIONS.VIEW_PROJECT,
    PERMISSIONS.EDIT_PROJECT,
    PERMISSIONS.DELETE_PROJECT,
    PERMISSIONS.ADD_COLLABORATORS,
    PERMISSIONS.REMOVE_COLLABORATORS,
    PERMISSIONS.UPLOAD_DOCUMENTS,
    PERMISSIONS.DELETE_DOCUMENTS,
    PERMISSIONS.VIEW_CONFIDENTIAL_DOCUMENTS,
    PERMISSIONS.CREATE_TRIAL_BALANCE,
    PERMISSIONS.EDIT_TRIAL_BALANCE,
    PERMISSIONS.VIEW_PLANNING,
    PERMISSIONS.EDIT_PLANNING,
    PERMISSIONS.VIEW_BRAINSTORMING,
    PERMISSIONS.EDIT_BRAINSTORMING,
    PERMISSIONS.VIEW_RISK_CONFIRMATION,
    PERMISSIONS.EDIT_RISK_CONFIRMATION,
    PERMISSIONS.VIEW_SUPPORTING_DOCUMENTS,
    PERMISSIONS.UPLOAD_SUPPORTING_DOCUMENTS,
    PERMISSIONS.REMOVE_SUPPORTING_DOCUMENTS,
    PERMISSIONS.APPROVE_RISK_CONFIRMATION,
    PERMISSIONS.CREATE_REPORTS,
    PERMISSIONS.APPROVE_REPORTS,
    PERMISSIONS.VIEW_ACTIVITY_LOG,
    PERMISSIONS.TRANSFER_PARTNERSHIP,
    PERMISSIONS.CHANGE_MEMBER_ROLE,
  ],
};

// ─── Helpers ──────────────────────────────────────────────────────────────────

export async function isSuperAdmin(ctx: any): Promise<boolean> {
  const userId = await getAuthUserId(ctx);
  if (!userId) return false;
  const user = await ctx.db.get(userId);
  return user?.email === SUPER_ADMIN_EMAIL;
}

export const getUserOrganizationRole = internalQuery({
  args: {
    userId: v.id("users"),
    organizationId: v.id("organizations"),
  },
  handler: async (ctx, args): Promise<Role | null> => {
    const membership = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization_and_user", (q) =>
        q.eq("organizationId", args.organizationId).eq("userId", args.userId)
      )
      .filter((q) => q.eq(q.field("isActive"), true))
      .first();
    return (membership?.role as Role) ?? null;
  },
});

export const getUserProjectRole = internalQuery({
  args: {
    userId: v.id("users"),
    projectId: v.id("auditProjects"),
  },
  handler: async (ctx, args): Promise<Role | null> => {
    const collab = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project_and_user", (q) =>
        q.eq("projectId", args.projectId).eq("userId", args.userId)
      )
      .first();
    return (collab?.role as Role) ?? null;
  },
});

// ─── Internal role resolver ────────────────────────────────────────────────────
async function resolveEffectiveRole(
  ctx: any,
  userId: Id<"users">,
  projectId?: Id<"auditProjects"> | null,
  organizationId?: Id<"organizations"> | null
): Promise<Role | null> {
  let bestRole: Role | null = null;
  let bestLevel = 0;

  const pick = (role: string | null) => {
    if (!role) return;
    const level = ROLE_HIERARCHY[role as Role] ?? 0;
    if (level > bestLevel) {
      bestLevel = level;
      bestRole = role as Role;
    }
  };

  if (projectId) {
    const projectRole = await ctx.runQuery(internal.rbac.getUserProjectRole, { userId, projectId });
    pick(projectRole);

    const project = await ctx.db.get(projectId);
    if (project?.organizationId) {
      const orgRole = await ctx.runQuery(internal.rbac.getUserOrganizationRole, {
        userId,
        organizationId: project.organizationId,
      });
      pick(orgRole);
    }
  }

  if (organizationId) {
    const orgRole = await ctx.runQuery(internal.rbac.getUserOrganizationRole, { userId, organizationId });
    pick(orgRole);
  }

  return bestRole;
}

// ─── Public queries ───────────────────────────────────────────────────────────

export const hasPermission = query({
  args: {
    permission: v.string(),
    projectId: v.optional(v.id("auditProjects")),
    organizationId: v.optional(v.id("organizations")),
  },
  handler: async (ctx, args): Promise<boolean> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return false;
    if (await isSuperAdmin(ctx)) return true;

    const role = await resolveEffectiveRole(ctx, userId, args.projectId, args.organizationId);
    if (!role) return false;
    return ROLE_PERMISSIONS[role]?.includes(args.permission) ?? false;
  },
});

/**
 * Auditors, Senior Auditors & Managers: only see projects they are explicitly invited to.
 * Admin, Partner: see ALL projects in their org.
 */
export const canAccessProject = query({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args): Promise<boolean> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return false;
    if (await isSuperAdmin(ctx)) return true;

    const project = await ctx.db.get(args.projectId);
    if (!project) return false;

    // Check explicit project collaborator record
    const projectRole = await ctx.runQuery(internal.rbac.getUserProjectRole, {
      userId,
      projectId: args.projectId,
    });
    if (projectRole) return true;

    // For senior_auditor/admin/partner org membership also grants access
    if (project.organizationId) {
      const orgRole = await ctx.runQuery(internal.rbac.getUserOrganizationRole, {
        userId,
        organizationId: project.organizationId,
      });
      if (orgRole && ["partner", "admin"].includes(orgRole)) return true;
    }

    return false;
  },
});

export const getUserEffectiveRole = query({
  args: {
    projectId: v.optional(v.id("auditProjects")),
    organizationId: v.optional(v.id("organizations")),
  },
  handler: async (ctx, args): Promise<string | null> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;
    if (await isSuperAdmin(ctx)) return "super_admin";
    return resolveEffectiveRole(ctx, userId, args.projectId, args.organizationId);
  },
});

// ─── Partner-specific ─────────────────────────────────────────────────────────

export const getProjectPartnerCount = query({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args): Promise<number> => {
    const partners = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project", (q) => q.eq("projectId", args.projectId))
      .filter((q) => q.eq(q.field("role"), "partner"))
      .collect();
    return partners.length;
  },
});

export const transferPartnership = mutation({
  args: {
    projectId: v.id("auditProjects"),
    fromUserId: v.id("users"),
    toUserId: v.id("users"),
  },
  handler: async (ctx, args) => {
    const currentUserId = await getAuthUserId(ctx);
    if (!currentUserId) throw new Error("Authentication required");

    const hasAccess = await ctx.runQuery(api.rbac.hasPermission, {
      permission: PERMISSIONS.TRANSFER_PARTNERSHIP,
      projectId: args.projectId,
    });
    if (!hasAccess) throw new Error("Only partners can transfer partnership");

    // Downgrade outgoing partner
    const fromCollab = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project_and_user", (q) =>
        q.eq("projectId", args.projectId).eq("userId", args.fromUserId)
      )
      .first();
    if (!fromCollab || fromCollab.role !== "partner") {
      throw new Error("Specified user is not a partner on this project");
    }
    await ctx.db.patch(fromCollab._id, { role: "senior_auditor" });

    // Upgrade incoming user
    const toCollab = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project_and_user", (q) =>
        q.eq("projectId", args.projectId).eq("userId", args.toUserId)
      )
      .first();
    if (toCollab) {
      await ctx.db.patch(toCollab._id, { role: "partner" });
    } else {
      await ctx.db.insert("projectCollaborators", {
        projectId: args.projectId,
        userId: args.toUserId,
        role: "partner",
        addedBy: currentUserId,
        permissions: [],
        addedAt: Date.now(),
      });
    }

    const project = await ctx.db.get(args.projectId);
    await ctx.db.insert("activityLog", {
      auditProjectId: args.projectId,
      organizationId: project?.organizationId,
      userId: currentUserId,
      action: "TRANSFER_PARTNERSHIP",
      entityType: "project_collaborator",
      entityId: args.toUserId,
      details: `Partnership transferred from ${args.fromUserId} to ${args.toUserId}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// ─── Risk Confirmation sign-off ────────────────────────────────────────────────

export const signOffRiskConfirmation = mutation({
  args: {
    confirmationId: v.id("riskConfirmations"),
    signOffRole: v.union(v.literal("manager"), v.literal("senior_auditor")),
    comments: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    const confirmation = await ctx.db.get(args.confirmationId);
    if (!confirmation) throw new Error("Confirmation not found");

    const hasAccess = await ctx.runQuery(api.rbac.hasPermission, {
      permission: PERMISSIONS.APPROVE_RISK_CONFIRMATION,
      projectId: confirmation.auditProjectId,
    });
    if (!hasAccess) throw new Error("Not authorized to sign off");

    const approval = { approvedBy: userId, approvedAt: Date.now(), comments: args.comments };

    if (args.signOffRole === "manager") {
      await ctx.db.patch(args.confirmationId, { managerApproval: approval });
    } else {
      await ctx.db.patch(args.confirmationId, { seniorAuditorApproval: approval });
    }

    const project = await ctx.db.get(confirmation.auditProjectId);
    await ctx.db.insert("activityLog", {
      auditProjectId: confirmation.auditProjectId,
      organizationId: project?.organizationId,
      userId,
      action: "SIGN_OFF_RISK_CONFIRMATION",
      entityType: "riskConfirmation",
      entityId: args.confirmationId,
      details: `${args.signOffRole} signed off on risk confirmation`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// ─── Convenience wrappers for mutations ───────────────────────────────────────

export async function requirePermission(
  ctx: any,
  permission: string,
  projectId?: Id<"auditProjects">,
  organizationId?: Id<"organizations">
) {
  const granted = await ctx.runQuery(api.rbac.hasPermission, {
    permission,
    projectId,
    organizationId,
  });
  if (!granted) throw new Error(`Access denied: Missing permission '${permission}'`);
}

export async function requireProjectAccess(ctx: any, projectId: Id<"auditProjects">) {
  const granted = await ctx.runQuery(api.rbac.canAccessProject, { projectId });
  if (!granted) throw new Error("Access denied: Cannot access this project");
}