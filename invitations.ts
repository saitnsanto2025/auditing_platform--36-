import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { isSuperAdmin, PERMISSIONS } from "./rbac";
import { api, internal } from "./_generated/api";

const SUPER_ADMIN_EMAIL = "ephraimlichuma.w@gmail.com";

// Helper: only Partner, Admin, or Super Admin can invite to an org
async function requireInvitePermission(ctx: any, organizationId: string) {
  const userId = await getAuthUserId(ctx);
  if (!userId) throw new Error("Authentication required");

  if (await isSuperAdmin(ctx)) return; // super admin always allowed

  const membership = await ctx.db
    .query("organizationMembers")
    .withIndex("by_organization_and_user", (q: any) =>
      q.eq("organizationId", organizationId).eq("userId", userId)
    )
    .filter((q: any) => q.eq(q.field("isActive"), true))
    .first();

  if (!membership) throw new Error("You are not a member of this organization");

  if (!["partner", "admin"].includes(membership.role)) {
    throw new Error("Only Partners and Admins can invite members to an organization");
  }
}

// Send invitation to join organization
export const sendInvitation = mutation({
  args: {
    organizationId: v.id("organizations"),
    email: v.string(),
    role: v.union(
      v.literal("partner"),
      v.literal("admin"),
      v.literal("senior_auditor"),
      v.literal("manager"),
      v.literal("auditor")
    ),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    // Only Partner, Admin, Super Admin can invite
    await requireInvitePermission(ctx, args.organizationId);

    const organization = await ctx.db.get(args.organizationId);
    if (!organization) throw new Error("Organization not found");

    // Check if invitee is already an ACTIVE member
    const userByEmail = await ctx.db
      .query("users")
      .filter((q) => q.eq(q.field("email"), args.email))
      .first();

    if (userByEmail) {
      const existingMembership = await ctx.db
        .query("organizationMembers")
        .withIndex("by_organization_and_user", (q) =>
          q.eq("organizationId", args.organizationId).eq("userId", userByEmail._id)
        )
        .first();

      // Only block if they are currently active — inactive/removed members can be re-invited
      if (existingMembership?.isActive === true) {
        throw new Error("User is already an active member of this organization");
      }
    }

    // Cancel any existing pending invitation for this email before creating a new one
    const existing = await ctx.db
      .query("invitations")
      .withIndex("by_organization_and_email", (q) =>
        q.eq("organizationId", args.organizationId).eq("email", args.email)
      )
      .filter((q) => q.eq(q.field("status"), "pending"))
      .first();

    if (existing) {
      // If the role is the same, it's a true duplicate — warn the caller
      if (existing.role === args.role) {
        throw new Error("An invitation has already been sent to this email");
      }
      // Otherwise cancel the old one and issue a new one with the updated role
      await ctx.db.patch(existing._id, { status: "cancelled", cancelledAt: Date.now() });
    }

    const token = crypto.randomUUID();
    const expiresAt = Date.now() + 7 * 24 * 60 * 60 * 1000; // 7 days

    const invitationId = await ctx.db.insert("invitations", {
      organizationId: args.organizationId,
      email: args.email,
      role: args.role,
      invitedBy: userId,
      token,
      status: "pending",
      expiresAt,
      createdAt: Date.now(),
    });

    await ctx.db.insert("activityLog", {
      organizationId: args.organizationId,
      userId,
      action: "SEND_INVITATION",
      entityType: "invitation",
      entityId: invitationId,
      details: `Sent invitation to ${args.email} as ${args.role}`,
      timestamp: Date.now(),
    });

    // Fetch inviter name for the email
    const inviter = await ctx.db.get(userId);
    const inviterName = (inviter as any)?.name ?? (inviter as any)?.email ?? "A team member";

    // Send invitation email (scheduled so it doesn't block the mutation)
    await ctx.scheduler.runAfter(0, internal.email.sendOrganizationInvitationEmail, {
      toEmail: args.email,
      organizationName: organization.name,
      inviterName,
      role: args.role,
    });

    return invitationId;
  },
});

// Get pending invitations for the logged-in user
export const getUserInvitations = query({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    const user = await ctx.db.get(userId);
    if (!user?.email) return [];

    const invitations = await ctx.db
      .query("invitations")
      .withIndex("by_email", (q) => q.eq("email", user.email!))
      .filter((q) => q.eq(q.field("status"), "pending"))
      .filter((q) => q.gt(q.field("expiresAt"), Date.now()))
      .collect();

    return await Promise.all(
      invitations.map(async (inv) => {
        const organization = await ctx.db.get(inv.organizationId);
        const inviter = await ctx.db.get(inv.invitedBy);
        return { ...inv, organization, inviter };
      })
    );
  },
});

// Accept invitation
export const acceptInvitation = mutation({
  args: { invitationId: v.id("invitations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    const user = await ctx.db.get(userId);
    if (!user?.email) throw new Error("User email not found");

    const invitation = await ctx.db.get(args.invitationId);
    if (!invitation) throw new Error("Invitation not found");
    if (invitation.status !== "pending") throw new Error("Invitation is no longer valid");
    if (invitation.expiresAt < Date.now()) throw new Error("Invitation has expired");
    if (invitation.email !== user.email) throw new Error("This invitation is not for your account");

    // Check for existing membership record (may be inactive from a previous removal)
    const existingMembership = await ctx.db
      .query("organizationMembers")
      .withIndex("by_organization_and_user", (q) =>
        q.eq("organizationId", invitation.organizationId).eq("userId", userId)
      )
      .first();

    if (existingMembership?.isActive === true) {
      throw new Error("You are already a member of this organization");
    }

    if (existingMembership) {
      // Re-activate a previously removed membership with the new role
      await ctx.db.patch(existingMembership._id, {
        role: invitation.role,
        isActive: true,
        addedBy: invitation.invitedBy,
        addedAt: Date.now(),
      });
    } else {
      await ctx.db.insert("organizationMembers", {
        organizationId: invitation.organizationId,
        userId,
        role: invitation.role,
        addedBy: invitation.invitedBy,
        addedAt: Date.now(),
        isActive: true,
      });
    }

    await ctx.db.patch(args.invitationId, { status: "accepted", acceptedAt: Date.now() });

    await ctx.db.insert("activityLog", {
      organizationId: invitation.organizationId,
      userId,
      action: "ACCEPT_INVITATION",
      entityType: "invitation",
      entityId: args.invitationId,
      details: `Accepted invitation as ${invitation.role}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// Decline invitation
export const declineInvitation = mutation({
  args: { invitationId: v.id("invitations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    const user = await ctx.db.get(userId);
    const invitation = await ctx.db.get(args.invitationId);
    if (!invitation) throw new Error("Invitation not found");
    if (invitation.email !== user?.email) throw new Error("Not your invitation");

    await ctx.db.patch(args.invitationId, { status: "declined", declinedAt: Date.now() });

    await ctx.db.insert("activityLog", {
      organizationId: invitation.organizationId,
      userId,
      action: "DECLINE_INVITATION",
      entityType: "invitation",
      entityId: args.invitationId,
      details: `Declined invitation as ${invitation.role}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// Get all invitations for an organization (Partner/Admin/Super Admin only)
export const getOrganizationInvitations = query({
  args: { organizationId: v.id("organizations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    // Must be Partner, Admin, or Super Admin
    if (!(await isSuperAdmin(ctx))) {
      const membership = await ctx.db
        .query("organizationMembers")
        .withIndex("by_organization_and_user", (q) =>
          q.eq("organizationId", args.organizationId).eq("userId", userId)
        )
        .filter((q) => q.eq(q.field("isActive"), true))
        .first();
      if (!membership || !["partner", "admin"].includes(membership.role)) return [];
    }

    const invitations = await ctx.db
      .query("invitations")
      .withIndex("by_organization", (q) => q.eq("organizationId", args.organizationId))
      .order("desc")
      .collect();

    return await Promise.all(
      invitations.map(async (inv) => {
        const inviter = await ctx.db.get(inv.invitedBy);
        return { ...inv, inviter };
      })
    );
  },
});

// Cancel invitation (Partner/Admin/Super Admin)
export const cancelInvitation = mutation({
  args: { invitationId: v.id("invitations") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    const invitation = await ctx.db.get(args.invitationId);
    if (!invitation) throw new Error("Invitation not found");

    await requireInvitePermission(ctx, invitation.organizationId);

    if (invitation.status !== "pending") throw new Error("Only pending invitations can be cancelled");

    await ctx.db.patch(args.invitationId, { status: "cancelled", cancelledAt: Date.now() });

    await ctx.db.insert("activityLog", {
      organizationId: invitation.organizationId,
      userId,
      action: "CANCEL_INVITATION",
      entityType: "invitation",
      entityId: args.invitationId,
      details: `Cancelled invitation to ${invitation.email}`,
      timestamp: Date.now(),
    });

    return true;
  },
});