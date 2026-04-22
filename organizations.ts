import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { requirePermission, PERMISSIONS, isSuperAdmin, SUPER_ADMIN_EMAIL } from "./rbac";
import { api } from "./_generated/api";

// ─── Create organization ───────────────────────────────────────────────────────
// Whoever creates an org automatically becomes a Partner in it.
// Only Partner, Admin, and Super Admin can create organizations.
export const createOrganization = mutation({
  args: {
    name: v.string(),
    description: v.optional(v.string()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    // Only Partner, Admin (or Super Admin) can create orgs
    // Senior Auditors can create projects but NOT organizations
    if (!(await isSuperAdmin(ctx))) {
      const anyMembership = await ctx.db
        .query("organizationMembers")
        .withIndex("by_user", (q) => q.eq("userId", userId))
        .filter((q) => q.eq(q.field("isActive"), true))
        .first();

      // If user has no org yet, allow only if they have no role yet (first-time partner creation)
      // Otherwise check they have partner/admin role somewhere
      if (anyMembership && !["partner", "admin"].includes(anyMembership.role)) {
        throw new Error("Only Partners and Admins can create organizations");
      }
    }

    const organizationId = await ctx.db.insert("organizations", {
      name: args.name,
      description: args.description,
      createdBy: userId,
      createdAt: Date.now(),
      isActive: true,
    });

    // Creator automatically becomes a Partner
    await ctx.db.insert("organizationMembers", {
      organizationId,
      userId,
      role: "partner",
      addedBy: userId,
      addedAt: Date.now(),
      isActive: true,
    });

    await ctx.db.insert("activityLog", {
      organizationId,
      userId,
      action: "CREATE_ORGANIZATION",
      entityType: "organization",
      entityId: organizationId,
      details: `Created organization: ${args.name}`,
      timestamp: Date.now(),
    });

    return organizationId;
  },
});

// ─── List organizations ────────────────────────────────────────────────────────
// Super Admin sees ALL organizations.
// Regular users see only orgs they belong to.
export const listOrganizations = query({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    if (await isSuperAdmin(ctx)) {
      // Super admin sees everything
      const orgs = await ctx.db.query("organizations").collect();
      return orgs.map((org) => ({ ...org, userRole: "super_admin" }));
    }

    const memberships = await ctx.db
      .query("organizationMembers")
      .withIndex("by_user", (q) => q.eq("userId", userId))
      .filter((q) => q.eq(q.field("isActive"), true))
      .collect();

    const organizations = [];
    for (const m of memberships) {
      const org = await ctx.db.get(m.organizationId);
      if (org && org.isActive !== false) {
        organizations.push({ ...org, userRole: m.role });
      }
    }
    return organizations;
  },
});

// ─── Get user's membership status (used for onboarding gate) ─────────────────
// Returns: { hasMembership, pendingInvitations }
export const getUserMembershipStatus = query({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return { hasMembership: false, pendingInvitations: 0 };

    const user = await ctx.db.get(userId);

    // Super admin is always "in"
    if (user?.email === SUPER_ADMIN_EMAIL) {
      return { hasMembership: true, pendingInvitations: 0, isSuperAdmin: true };
    }

    const membership = await ctx.db
      .query("organizationMembers")
      .withIndex("by_user", (q) => q.eq("userId", userId))
      .filter((q) => q.eq(q.field("isActive"), true))
      .first();

    let pendingInvitations = 0;
    if (!membership && user?.email) {
      const invites = await ctx.db
        .query("invitations")
        .withIndex("by_email", (q) => q.eq("email", user.email!))
        .filter((q) => q.eq(q.field("status"), "pending"))
        .filter((q) => q.gt(q.field("expiresAt"), Date.now()))
        .collect();
      pendingInvitations = invites.length;
    }

    return {
      hasMembership: !!membership,
      pendingInvitations,
      isSuperAdmin: false,
    };
  },
});

// ─── Get organization ─────────────────────────────────────────────────────────
export const getOrganization = query({
  args: { organizationId: v.id("organizations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;

    const org = await ctx.db.get(args.organizationId);
    if (!org) return null;

    if (await isSuperAdmin(ctx)) return { ...org, userRole: "super_admin" };

    const membership = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization_and_user", (q) =>
        q.eq("organizationId", args.organizationId).eq("userId", userId)
      )
      .filter((q) => q.eq(q.field("isActive"), true))
      .first();

    if (!membership) return null;
    return { ...org, userRole: membership.role };
  },
});

// ─── Add member ───────────────────────────────────────────────────────────────
export const addOrganizationMember = mutation({
  args: {
    organizationId: v.id("organizations"),
    userId: v.id("users"),
    role: v.union(
      v.literal("partner"),
      v.literal("admin"),
      v.literal("senior_auditor"),
      v.literal("manager"),
      v.literal("auditor")
    ),
  },
  handler: async (ctx, args) => {
    const currentUserId = await getAuthUserId(ctx);
    if (!currentUserId) throw new Error("Authentication required");

    await requirePermission(ctx, PERMISSIONS.MANAGE_ORGANIZATION, undefined, args.organizationId);

    const existing = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization_and_user", (q) =>
        q.eq("organizationId", args.organizationId).eq("userId", args.userId)
      )
      .first();

    if (existing) {
      await ctx.db.patch(existing._id, { role: args.role, isActive: true, addedBy: currentUserId, addedAt: Date.now() });
    } else {
      await ctx.db.insert("organizationMembers", {
        organizationId: args.organizationId,
        userId: args.userId,
        role: args.role,
        addedBy: currentUserId,
        addedAt: Date.now(),
        isActive: true,
      });
    }

    await ctx.db.insert("activityLog", {
      organizationId: args.organizationId,
      userId: currentUserId,
      action: "ADD_ORGANIZATION_MEMBER",
      entityType: "organization_member",
      entityId: args.userId,
      details: `Added user as ${args.role}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// ─── Remove member ────────────────────────────────────────────────────────────
export const removeOrganizationMember = mutation({
  args: {
    organizationId: v.id("organizations"),
    userId: v.id("users"),
  },
  handler: async (ctx, args) => {
    const currentUserId = await getAuthUserId(ctx);
    if (!currentUserId) throw new Error("Authentication required");

    // Check org-level role directly — partner/admin can remove members
    if (!(await isSuperAdmin(ctx))) {
      const callerMembership = await ctx.db
        .query("organizationMembers")
        .withIndex("by_organization_and_user", (q) =>
          q.eq("organizationId", args.organizationId).eq("userId", currentUserId)
        )
        .filter((q) => q.eq(q.field("isActive"), true))
        .first();

      if (!callerMembership || !["partner", "admin"].includes(callerMembership.role)) {
        throw new Error("Only Partners and Admins can remove organization members");
      }
    }

    // Prevent self-removal
    if (args.userId.toString() === currentUserId.toString()) {
      throw new Error("You cannot remove yourself from the organization");
    }

    const membership = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization_and_user", (q) =>
        q.eq("organizationId", args.organizationId).eq("userId", args.userId)
      )
      .filter((q) => q.eq(q.field("isActive"), true))
      .first();

    if (!membership) {
      throw new Error("Member not found in this organization");
    }

    await ctx.db.patch(membership._id, { isActive: false });
    await ctx.db.insert("activityLog", {
      organizationId: args.organizationId,
      userId: currentUserId,
      action: "REMOVE_ORGANIZATION_MEMBER",
      entityType: "organization_member",
      entityId: args.userId,
      details: `Removed user from organization`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// ─── Update member role ───────────────────────────────────────────────────────
export const updateMemberRole = mutation({
  args: {
    organizationId: v.id("organizations"),
    userId: v.id("users"),
    role: v.union(
      v.literal("partner"),
      v.literal("admin"),
      v.literal("senior_auditor"),
      v.literal("manager"),
      v.literal("auditor")
    ),
  },
  handler: async (ctx, args) => {
    const currentUserId = await getAuthUserId(ctx);
    if (!currentUserId) throw new Error("Authentication required");

    // Only partner (or super admin) can change roles
    if (!(await isSuperAdmin(ctx))) {
      const callerMembership = await ctx.db
        .query("organizationMembers")
        .withIndex("by_organization_and_user", (q) =>
          q.eq("organizationId", args.organizationId).eq("userId", currentUserId)
        )
        .filter((q) => q.eq(q.field("isActive"), true))
        .first();

      if (!callerMembership || callerMembership.role !== "partner") {
        throw new Error("Only Partners can change member roles");
      }
    }

    const membership = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization_and_user", (q) =>
        q.eq("organizationId", args.organizationId).eq("userId", args.userId)
      )
      .filter((q) => q.eq(q.field("isActive"), true))
      .first();

    if (!membership) {
      throw new Error("Member not found in this organization");
    }

    await ctx.db.patch(membership._id, { role: args.role });

    await ctx.db.insert("activityLog", {
      organizationId: args.organizationId,
      userId: currentUserId,
      action: "UPDATE_MEMBER_ROLE",
      entityType: "organization_member",
      entityId: args.userId,
      details: `Changed member role to ${args.role}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// ─── List members ─────────────────────────────────────────────────────────────
export const listOrganizationMembers = query({
  args: { organizationId: v.id("organizations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    // Super admin or Partner/Admin can view members
    if (!(await isSuperAdmin(ctx))) {
      const membership = await ctx.db
        .query("organizationMembers")
        .withIndex("by_organization_and_user", (q) =>
          q.eq("organizationId", args.organizationId).eq("userId", userId)
        )
        .filter((q) => q.eq(q.field("isActive"), true))
        .first();
      if (!membership) return [];
    }

    const memberships = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization", (q) => q.eq("organizationId", args.organizationId))
      .filter((q) => q.eq(q.field("isActive"), true))
      .collect();

    const members = [];
    for (const m of memberships) {
      const user = await ctx.db.get(m.userId);
      if (user) members.push({ ...user, role: m.role, addedAt: m.addedAt });
    }
    return members;
  },
});

// ─── List org users for project collaborator lookup ───────────────────────────
export const listAllUsersInProjectOrg = query({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    const project = await ctx.db.get(args.projectId);
    if (!project?.organizationId) return [];

    const hasAccess = await ctx.runQuery(api.rbac.hasPermission, {
      permission: PERMISSIONS.ADD_COLLABORATORS,
      projectId: args.projectId,
    });
    if (!hasAccess) return [];

    const memberships = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization", (q) => q.eq("organizationId", project.organizationId!))
      .filter((q) => q.eq(q.field("isActive"), true))
      .collect();

    const users = [];
    for (const m of memberships) {
      const user = await ctx.db.get(m.userId);
      if (user) users.push({ ...user, orgRole: m.role });
    }
    return users;
  },
});