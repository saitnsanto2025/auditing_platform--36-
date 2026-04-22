import { query, mutation } from "./_generated/server";
import { v } from "convex/values";
import { getAuthUserId } from "@convex-dev/auth/server";
import { requirePermission, requireProjectAccess, PERMISSIONS, isSuperAdmin } from "./rbac";
import { internal } from "./_generated/api";
import { api } from "./_generated/api";

// Create audit project
export const createAuditProject = mutation({
  args: {
    name: v.string(),
    clientName: v.string(),
    auditPeriod: v.string(),
    organizationId: v.id("organizations"),
    description: v.optional(v.string()),
    dueDate: v.optional(v.number()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Authentication required");
    }

    // Check if user can create projects
    await requirePermission(ctx, PERMISSIONS.CREATE_PROJECT, undefined, args.organizationId);

    const projectId = await ctx.db.insert("auditProjects", {
      name: args.name,
      clientName: args.clientName,
      auditPeriod: args.auditPeriod,
      organizationId: args.organizationId,
      status: "trial_balance",
      createdBy: userId,
      description: args.description,
      dueDate: args.dueDate,
      createdAt: Date.now(),
    });

    // Get user's role in organization to assign appropriate project role
    const orgRole = await ctx.runQuery(internal.rbac.getUserOrganizationRole, {
      userId,
      organizationId: args.organizationId,
    });

    // Add creator as project collaborator with their organization role
    await ctx.db.insert("projectCollaborators", {
      projectId,
      userId,
      role: orgRole || "senior_auditor",
      addedBy: userId,
      permissions: [],
      addedAt: Date.now(),
    });

    // Log activity
    await ctx.db.insert("activityLog", {
      auditProjectId: projectId,
      organizationId: args.organizationId,
      userId,
      action: "CREATE_PROJECT",
      entityType: "audit_project",
      entityId: projectId,
      details: `Created audit project: ${args.name}`,
      timestamp: Date.now(),
    });

    return projectId;
  },
});

// List audit projects
export const listAuditProjects = query({
  args: {
    organizationId: v.optional(v.id("organizations")),
  },
  handler: async (ctx, args): Promise<any[]> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    let projects: any[] = [];
    const seenIds = new Set<string>();

    if (args.organizationId) {
      // Get projects for specific organization
      const orgProjects = await ctx.db
        .query("auditProjects")
        .withIndex("by_organization", (q) => q.eq("organizationId", args.organizationId!))
        .collect();

      // Filter projects based on user access
      for (const project of orgProjects) {
        if (seenIds.has(project._id)) continue;
        const canAccess = await ctx.runQuery(api.rbac.canAccessProject, {
          projectId: project._id,
        });
        if (canAccess) {
          seenIds.add(project._id);
          projects.push(project);
        }
      }
    } else {
      // Get all projects user has access to across all organizations
      if (await isSuperAdmin(ctx)) {
        projects = await ctx.db.query("auditProjects").collect();
        projects.forEach(p => seenIds.add(p._id));
      } else {
        // Get user's organization memberships
        const memberships = await ctx.db
          .query("organizationMembers")
          .withIndex("by_user", (q) => q.eq("userId", userId))
          .filter((q) => q.eq(q.field("isActive"), true))
          .collect();

        for (const membership of memberships) {
          const orgProjects = await ctx.db
            .query("auditProjects")
            .withIndex("by_organization", (q) => q.eq("organizationId", membership.organizationId))
            .collect();

          for (const project of orgProjects) {
            if (seenIds.has(project._id)) continue;
            const canAccess = await ctx.runQuery(api.rbac.canAccessProject, {
              projectId: project._id,
            });
            if (canAccess) {
              seenIds.add(project._id);
              projects.push(project);
            }
          }
        }

        // Also get projects where user is directly a collaborator
        const collaborations = await ctx.db
          .query("projectCollaborators")
          .withIndex("by_user", (q) => q.eq("userId", userId))
          .collect();

        for (const collaboration of collaborations) {
          if (seenIds.has(collaboration.projectId)) continue;
          const project = await ctx.db.get(collaboration.projectId);
          if (project) {
            seenIds.add(project._id);
            projects.push(project);
          }
        }
      }
    }

    // Add user role information to each project
    const projectsWithRoles = [];
    for (const project of projects) {
      const userRole: string | null = await ctx.runQuery(api.rbac.getUserEffectiveRole, {
        projectId: project._id,
        organizationId: project.organizationId,
      });

      projectsWithRoles.push({
        ...project,
        userRole,
      });
    }

    return projectsWithRoles;
  },
});

// Get audit project details
export const getAuditProject = query({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args): Promise<any> => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;

    await requireProjectAccess(ctx, args.projectId);

    const project = await ctx.db.get(args.projectId);
    if (!project) return null;

    const userRole: string | null = await ctx.runQuery(api.rbac.getUserEffectiveRole, {
      projectId: args.projectId,
      organizationId: project.organizationId,
    });

    return {
      ...project,
      userRole,
    };
  },
});

// Update audit project
export const updateAuditProject = mutation({
  args: {
    projectId: v.id("auditProjects"),
    name: v.optional(v.string()),
    clientName: v.optional(v.string()),
    auditPeriod: v.optional(v.string()),
    description: v.optional(v.string()),
    dueDate: v.optional(v.number()),
    status: v.optional(v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("completed")
    )),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Authentication required");
    }

    // If only navigating steps, allow all project members (auditor, manager, etc.)
    // If editing project details (name, client, etc.), require EDIT_PROJECT permission
    const isOnlyStatusChange = args.status !== undefined &&
      args.name === undefined &&
      args.clientName === undefined &&
      args.auditPeriod === undefined &&
      args.description === undefined &&
      args.dueDate === undefined;

    if (isOnlyStatusChange) {
      await requirePermission(ctx, PERMISSIONS.NAVIGATE_STEPS, args.projectId);
    } else {
      await requirePermission(ctx, PERMISSIONS.EDIT_PROJECT, args.projectId);
    }

    const project = await ctx.db.get(args.projectId);
    if (!project) {
      throw new Error("Project not found");
    }

    const updates: any = {};
    if (args.name !== undefined) updates.name = args.name;
    if (args.clientName !== undefined) updates.clientName = args.clientName;
    if (args.auditPeriod !== undefined) updates.auditPeriod = args.auditPeriod;
    if (args.description !== undefined) updates.description = args.description;
    if (args.dueDate !== undefined) updates.dueDate = args.dueDate;
    if (args.status !== undefined) updates.status = args.status;

    await ctx.db.patch(args.projectId, updates);

    // Log activity
    await ctx.db.insert("activityLog", {
      auditProjectId: args.projectId,
      organizationId: project.organizationId,
      userId,
      action: "UPDATE_PROJECT",
      entityType: "audit_project",
      entityId: args.projectId,
      details: `Updated project: ${Object.keys(updates).join(", ")}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// Delete audit project
export const deleteAuditProject = mutation({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) {
      throw new Error("Authentication required");
    }

    await requirePermission(ctx, PERMISSIONS.DELETE_PROJECT, args.projectId);

    const project = await ctx.db.get(args.projectId);
    if (!project) {
      throw new Error("Project not found");
    }

    await ctx.db.delete(args.projectId);

    // Log activity
    await ctx.db.insert("activityLog", {
      organizationId: project.organizationId,
      userId,
      action: "DELETE_PROJECT",
      entityType: "audit_project",
      entityId: args.projectId,
      details: `Deleted project: ${project.name}`,
      timestamp: Date.now(),
    });

    return true;
  },
});

// Add collaborator to project
export const addProjectCollaborator = mutation({
  args: {
    projectId: v.id("auditProjects"),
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
    if (!currentUserId) {
      throw new Error("Authentication required");
    }

    await requirePermission(ctx, PERMISSIONS.ADD_COLLABORATORS, args.projectId);

    const project = await ctx.db.get(args.projectId);
    if (!project) {
      throw new Error("Project not found");
    }

    // Check if user is already a collaborator
    const existingCollaboration = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project_and_user", (q) => 
        q.eq("projectId", args.projectId).eq("userId", args.userId)
      )
      .first();

    // Enforce max 3 Partners per project
    if (args.role === "partner") {
      const partnerCount = await ctx.runQuery(api.rbac.getProjectPartnerCount, {
        projectId: args.projectId,
      });
      const isExistingPartner = existingCollaboration?.role === "partner";
      if (!isExistingPartner && partnerCount >= 3) {
        throw new Error("A project can have a maximum of 3 Partners");
      }
    }

    if (existingCollaboration) {
      // Update existing collaboration
      await ctx.db.patch(existingCollaboration._id, {
        role: args.role,
        addedBy: currentUserId,
        addedAt: Date.now(),
      });
    } else {
      // Create new collaboration
      await ctx.db.insert("projectCollaborators", {
        projectId: args.projectId,
        userId: args.userId,
        role: args.role,
        addedBy: currentUserId,
        permissions: [],
        addedAt: Date.now(),
      });
    }

    // Log activity
    await ctx.db.insert("activityLog", {
      auditProjectId: args.projectId,
      organizationId: project.organizationId,
      userId: currentUserId,
      action: "ADD_PROJECT_COLLABORATOR",
      entityType: "project_collaborator",
      entityId: args.userId,
      details: `Added user as ${args.role}`,
      timestamp: Date.now(),
    });

    // Send project notification email to the added user
    const addedUser = await ctx.db.get(args.userId);
    const addedByUser = await ctx.db.get(currentUserId);
    const organizationId = project.organizationId;
    const organization = organizationId ? await ctx.db.get(organizationId) : null;

    if (addedUser && (addedUser as any).email) {
      const addedUserName = (addedUser as any).name ?? (addedUser as any).email ?? "Team member";
      const addedByName = (addedByUser as any)?.name ?? (addedByUser as any)?.email ?? "A team member";
      const organizationName = (organization as any)?.name ?? "your organization";

      await ctx.scheduler.runAfter(0, internal.email.sendProjectCollaboratorEmail, {
        toEmail: (addedUser as any).email,
        toName: addedUserName,
        projectName: project.name,
        organizationName,
        addedByName,
        role: args.role,
      });
    }

    return true;
  },
});

// Remove collaborator from project
export const removeProjectCollaborator = mutation({
  args: {
    projectId: v.id("auditProjects"),
    userId: v.id("users"),
  },
  handler: async (ctx, args) => {
    const currentUserId = await getAuthUserId(ctx);
    if (!currentUserId) {
      throw new Error("Authentication required");
    }

    await requirePermission(ctx, PERMISSIONS.REMOVE_COLLABORATORS, args.projectId);

    const project = await ctx.db.get(args.projectId);
    if (!project) {
      throw new Error("Project not found");
    }

    // Find and remove collaboration
    const collaboration = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project_and_user", (q) => 
        q.eq("projectId", args.projectId).eq("userId", args.userId)
      )
      .first();

    if (collaboration) {
      await ctx.db.delete(collaboration._id);

      // Log activity
      await ctx.db.insert("activityLog", {
        auditProjectId: args.projectId,
        organizationId: project.organizationId,
        userId: currentUserId,
        action: "REMOVE_PROJECT_COLLABORATOR",
        entityType: "project_collaborator",
        entityId: args.userId,
        details: `Removed user from project`,
        timestamp: Date.now(),
      });
    }

    return true;
  },
});

// List project collaborators
export const listProjectCollaborators = query({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    await requireProjectAccess(ctx, args.projectId);

    const collaborations = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project", (q) => q.eq("projectId", args.projectId))
      .collect();

    const collaborators = [];
    for (const collaboration of collaborations) {
      const user = await ctx.db.get(collaboration.userId);
      if (user) {
        collaborators.push({
          ...user,
          role: collaboration.role,
          addedAt: collaboration.addedAt,
        });
      }
    }

    return collaborators;
  },
});

// Legacy function for backward compatibility
export const listProjects = query({
  args: {},
  handler: async (ctx): Promise<any[]> => {
    return await ctx.runQuery(api.auditProjects.listAuditProjects, {});
  },
});

// Get activity log for project
export const getActivityLog = query({
  args: { 
    projectId: v.id("auditProjects"),
    limit: v.optional(v.number()),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return [];

    await requirePermission(ctx, PERMISSIONS.VIEW_ACTIVITY_LOG, args.projectId);

    const activities = await ctx.db
      .query("activityLog")
      .withIndex("by_audit_project", (q) => q.eq("auditProjectId", args.projectId))
      .order("desc")
      .take(args.limit || 50);

    return activities;
  },
});


// ── Per-user step navigation ─────────────────────────────────────────────────

// Get the current user's personal step for a project.
// Falls back to the project's status if no personal record exists yet.
export const getUserProjectStep = query({
  args: { projectId: v.id("auditProjects") },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return null;

    const progress = await ctx.db
      .query("userProjectProgress")
      .withIndex("by_project_and_user", (q) =>
        q.eq("projectId", args.projectId).eq("userId", userId)
      )
      .first();

    if (progress) return progress.currentStep;

    // No personal record yet — default to the project's current status
    // "understanding" is a legacy status not in the step navigator; remap it to "planning"
    const project = await ctx.db.get(args.projectId);
    const status = project?.status ?? "trial_balance";
    return status === "understanding" ? "planning" : status;
  },
});

// Set the current user's personal step for a project
export const setUserProjectStep = mutation({
  args: {
    projectId: v.id("auditProjects"),
    step: v.union(
      v.literal("trial_balance"),
      v.literal("planning"),
      v.literal("brainstorming"),
      v.literal("risk_confirmation"),
      v.literal("reporting"),
      v.literal("completed")
    ),
  },
  handler: async (ctx, args) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) throw new Error("Authentication required");

    await requirePermission(ctx, PERMISSIONS.NAVIGATE_STEPS, args.projectId);

    const existing = await ctx.db
      .query("userProjectProgress")
      .withIndex("by_project_and_user", (q) =>
        q.eq("projectId", args.projectId).eq("userId", userId)
      )
      .first();

    if (existing) {
      await ctx.db.patch(existing._id, { currentStep: args.step, updatedAt: Date.now() });
    } else {
      await ctx.db.insert("userProjectProgress", {
        projectId: args.projectId,
        userId,
        currentStep: args.step,
        updatedAt: Date.now(),
      });
    }

    return args.step;
  },
});
// Get the current user's personal step for ALL their projects at once.
// Returns a map of projectId -> currentStep so the dashboard can show accurate steps.
export const getUserStepsForAllProjects = query({
  args: {},
  handler: async (ctx) => {
    const userId = await getAuthUserId(ctx);
    if (!userId) return {};

    const allProgress = await ctx.db
      .query("userProjectProgress")
      .withIndex("by_user", (q) => q.eq("userId", userId))
      .collect();

    const result: Record<string, string> = {};
    for (const p of allProgress) {
      result[p.projectId] = p.currentStep;
    }
    return result;
  },
});
// Update a project collaborator's role (Partner and Admin only)
export const updateCollaboratorRole = mutation({
  args: {
    projectId: v.id("auditProjects"),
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

    await requirePermission(ctx, PERMISSIONS.CHANGE_MEMBER_ROLE, args.projectId);

    const project = await ctx.db.get(args.projectId);
    if (!project) throw new Error("Project not found");

    // Enforce max 3 Partners per project
    if (args.role === "partner") {
      const partnerCount = await ctx.runQuery(api.rbac.getProjectPartnerCount, {
        projectId: args.projectId,
      });
      const collab = await ctx.db
        .query("projectCollaborators")
        .withIndex("by_project_and_user", (q) =>
          q.eq("projectId", args.projectId).eq("userId", args.userId)
        )
        .first();
      const isAlreadyPartner = collab?.role === "partner";
      if (!isAlreadyPartner && partnerCount >= 3) {
        throw new Error("A project can have a maximum of 3 Partners");
      }
    }

    const collaboration = await ctx.db
      .query("projectCollaborators")
      .withIndex("by_project_and_user", (q) =>
        q.eq("projectId", args.projectId).eq("userId", args.userId)
      )
      .first();

    if (!collaboration) throw new Error("User is not a collaborator on this project");

    const previousRole = collaboration.role;
    await ctx.db.patch(collaboration._id, { role: args.role });

    await ctx.db.insert("activityLog", {
      auditProjectId: args.projectId,
      organizationId: project.organizationId,
      userId: currentUserId,
      action: "UPDATE_COLLABORATOR_ROLE",
      entityType: "project_collaborator",
      entityId: args.userId,
      details: `Changed role from ${previousRole} to ${args.role}`,
      timestamp: Date.now(),
    });

    return true;
  },
});