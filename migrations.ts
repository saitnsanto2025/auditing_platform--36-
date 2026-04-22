import { mutation } from "./_generated/server";
import { getAuthUserId } from "@convex-dev/auth/server";
import { isSuperAdmin } from "./rbac";

// Migration function to update owner roles to partner roles
export const migrateOwnerToPartner = mutation({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Authentication required");
    }

    // Only super admin can run migrations
    if (!(await isSuperAdmin(ctx))) {
      throw new Error("Only super admin can run migrations");
    }

    // Update organization members with owner role to partner
    const orgMembers = await ctx.db
      .query("organizationMembers")
      .filter((q) => q.eq(q.field("role"), "owner"))
      .collect();

    for (const member of orgMembers) {
      await ctx.db.patch(member._id, { role: "partner" });
    }

    // Update project collaborators with owner role to partner
    const projectCollaborators = await ctx.db
      .query("projectCollaborators")
      .filter((q) => q.eq(q.field("role"), "owner"))
      .collect();

    for (const collaborator of projectCollaborators) {
      await ctx.db.patch(collaborator._id, { role: "partner" });
    }

    return {
      updatedOrgMembers: orgMembers.length,
      updatedProjectCollaborators: projectCollaborators.length,
    };
  },
});
