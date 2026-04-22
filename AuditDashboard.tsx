import { useState } from "react";
import { useQuery } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { ProjectList } from "./ProjectList";
import { CreateProjectModal } from "./CreateProjectModal";
import { AuditWorkflow } from "./AuditWorkflow";
import { OrganizationManagement } from "./OrganizationManagement";

const SUPER_ADMIN_EMAIL = "ephraimlichuma.w@gmail.com";
const CAN_CREATE_PROJECT = ["partner", "admin", "manager", "super_admin"];

const roleChips: Record<string, { bg: string; text: string; label: string }> = {
  super_admin:    { bg: "rgba(201,168,76,0.15)", text: "#8a6200", label: "Super Admin" },
  partner:        { bg: "rgba(201,168,76,0.12)", text: "#9a6f00", label: "Partner" },
  admin:          { bg: "rgba(201,168,76,0.12)", text: "#9a6f00", label: "Admin" },
  senior_auditor: { bg: "rgba(201,168,76,0.10)", text: "#b8860b", label: "Senior Auditor" },
  manager:        { bg: "rgba(59,130,246,0.10)", text: "#1d4ed8", label: "Manager" },
  auditor:        { bg: "rgba(59,130,246,0.08)", text: "#2563eb", label: "Auditor" },
};

const statusChips: Record<string, { bg: string; text: string }> = {
  trial_balance:     { bg: "rgba(201,168,76,0.12)", text: "#b8860b" },
  planning:          { bg: "rgba(201,168,76,0.18)", text: "#9a6f00" },
  brainstorming:     { bg: "rgba(201,168,76,0.15)", text: "#9a6f00" },
  risk_confirmation: { bg: "rgba(184,134,11,0.15)", text: "#8a5f00" },
  reporting:         { bg: "rgba(59,130,246,0.12)", text: "#1d4ed8" },
  completed:         { bg: "rgba(22,163,74,0.12)",  text: "#15803d" },
};

export function AuditDashboard() {
  const [selectedProjectId, setSelectedProjectId] = useState<Id<"auditProjects"> | null>(null);
  const [showCreateModal, setShowCreateModal] = useState(false);
  const [selectedOrganizationId, setSelectedOrganizationId] = useState<Id<"organizations"> | null>(null);
  const [expandedOrgId, setExpandedOrgId] = useState<Id<"organizations"> | null>(null);

  const user = useQuery(api.auth.loggedInUser);
  const organizations = useQuery(api.organizations.listOrganizations);
  const projects = useQuery(api.auditProjects.listAuditProjects, {});
  const userSteps = useQuery(api.auditProjects.getUserStepsForAllProjects);

  const selectedProject = useQuery(
    api.auditProjects.getAuditProject,
    selectedProjectId ? { projectId: selectedProjectId } : "skip"
  );

  const isSuperAdmin = user?.email === SUPER_ADMIN_EMAIL;

  const userHighestRole = isSuperAdmin
    ? "super_admin"
    : (organizations as any[])?.reduce((best: string | null, org: any) => {
        const HIERARCHY: Record<string, number> = { auditor: 1, manager: 2, senior_auditor: 3, admin: 4, partner: 5 };
        if (!best) return org.userRole;
        return (HIERARCHY[org.userRole] || 0) > (HIERARCHY[best] || 0) ? org.userRole : best;
      }, null);

  const canCreateProject = CAN_CREATE_PROJECT.includes(userHighestRole || "");

  if (selectedProject) {
    return <AuditWorkflow project={selectedProject} onBack={() => setSelectedProjectId(null)} />;
  }

  if (selectedOrganizationId) {
    return (
      <div className="space-y-6">
        <button
          onClick={() => setSelectedOrganizationId(null)}
          className="flex items-center gap-2 text-sm font-semibold transition-colors"
          style={{ color: "var(--on-surface-variant)" }}
          onMouseEnter={e => (e.currentTarget.style.color = "var(--on-surface)")}
          onMouseLeave={e => (e.currentTarget.style.color = "var(--on-surface-variant)")}
        >
          ← Back to Dashboard
        </button>
        <OrganizationManagement organizationId={selectedOrganizationId} />
      </div>
    );
  }

  // ── Super Admin view ─────────────────────────────────────────────────────────
  if (isSuperAdmin) {
    return (
      <div className="space-y-8">
        <div className="flex justify-between items-center">
          <div>
            <h1 className="text-3xl font-bold" style={{ color: "var(--on-surface)", letterSpacing: "-0.02em" }}>
              Super Admin Dashboard
            </h1>
            <p className="mt-1 text-sm" style={{ color: "var(--on-surface-variant)" }}>
              Full visibility across all organizations and projects
            </p>
          </div>
          <span className="px-3 py-1 text-xs font-bold rounded-full" style={{ background: "rgba(201,168,76,0.2)", color: "#e8c96d" }}>
            ⚡ Super Admin
          </span>
        </div>

        <section>
          <p className="text-xs uppercase tracking-widest font-bold mb-4" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
            All Organizations ({organizations?.length ?? 0})
          </p>
          <div className="space-y-4">
            {organizations?.map((org: any) => (
              <SuperAdminOrgCard
                key={org._id}
                org={org}
                onManage={() => setSelectedOrganizationId(org._id)}
                onSelectProject={setSelectedProjectId}
                expanded={expandedOrgId === org._id}
                onToggleExpand={() => setExpandedOrgId(expandedOrgId === org._id ? null : org._id)}
              />
            ))}
            {(!organizations || organizations.length === 0) && (
              <div className="text-center py-12 rounded-lg" style={{ background: "var(--surface-container-lowest)" }}>
                <p style={{ color: "var(--on-surface-variant)" }}>No organizations have been created yet.</p>
              </div>
            )}
          </div>
        </section>
      </div>
    );
  }

  // ── Regular user dashboard ───────────────────────────────────────────────────
  return (
    <div className="space-y-8">
      {/* Header */}
      <div className="flex justify-between items-center">
        <div>
          <h1 className="text-3xl font-bold" style={{ color: "var(--on-surface)", letterSpacing: "-0.02em" }}>
            Audit Dashboard
          </h1>
          <p className="mt-1 text-sm" style={{ color: "var(--on-surface-variant)" }}>
            Welcome back{user?.name ? `, ${user.name}` : ""}
          </p>
        </div>
        {canCreateProject && (
          <button
            onClick={() => setShowCreateModal(true)}
            className="flex items-center gap-2 px-5 py-2.5 rounded-lg text-white text-sm font-semibold primary-gradient transition-all"
            style={{ boxShadow: "0 2px 12px rgba(201,168,76,0.3)" }}
            onMouseEnter={e => (e.currentTarget.style.opacity = "0.9")}
            onMouseLeave={e => (e.currentTarget.style.opacity = "1")}
          >
            <span className="text-base leading-none">+</span>
            <span>New Project</span>
          </button>
        )}
      </div>

      {/* Organizations */}
      {organizations && organizations.length > 0 && (
        <section>
          <p className="text-xs uppercase tracking-widest font-bold mb-4" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
            Your Organizations
          </p>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
            {organizations.map((org: any) => (
              <div
                key={org._id}
                className="rounded-lg p-5 flex flex-col gap-3 transition-all"
                style={{ background: "var(--surface-container-lowest)", boxShadow: "0 2px 8px -2px rgba(0,0,0,0.25)" }}
                onMouseEnter={e => (e.currentTarget as HTMLDivElement).style.boxShadow = "0 8px 24px -4px rgba(0,0,0,0.35)"}
                onMouseLeave={e => (e.currentTarget as HTMLDivElement).style.boxShadow = "0 2px 8px -2px rgba(0,0,0,0.25)"}
              >
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <h3 className="font-semibold text-sm" style={{ color: "var(--on-surface)" }}>{org.name}</h3>
                    {org.description && (
                      <p className="text-xs mt-0.5 line-clamp-2" style={{ color: "var(--on-surface-variant)" }}>{org.description}</p>
                    )}
                  </div>
                  <RoleBadge role={org.userRole} />
                </div>
                {["partner", "admin"].includes(org.userRole) && (
                  <button
                    onClick={() => setSelectedOrganizationId(org._id)}
                    className="text-xs font-semibold self-start transition-colors"
                    style={{ color: "var(--on-surface-variant)" }}
                    onMouseEnter={e => (e.currentTarget.style.color = "var(--on-surface)")}
                    onMouseLeave={e => (e.currentTarget.style.color = "var(--on-surface-variant)")}
                  >
                    Manage Members →
                  </button>
                )}
              </div>
            ))}
          </div>
        </section>
      )}

      {/* Projects */}
      <section>
        <p className="text-xs uppercase tracking-widest font-bold mb-4" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
          Audit Projects{projects ? ` (${projects.length})` : ""}
        </p>
        <ProjectList
          projects={(projects ?? []).filter(Boolean)}
          onSelectProject={setSelectedProjectId}
          userSteps={userSteps ?? {}}
          userHighestRole={userHighestRole}
        />
      </section>

      {showCreateModal && (
        <CreateProjectModal
          organizations={(organizations as any[]) ?? []}
          onClose={() => setShowCreateModal(false)}
          onSuccess={(projectId) => {
            setShowCreateModal(false);
            setSelectedProjectId(projectId);
          }}
        />
      )}
    </div>
  );
}

// ── Sub-components ─────────────────────────────────────────────────────────────

function RoleBadge({ role }: { role: string }) {
  const chip = roleChips[role] ?? { bg: "rgba(201,168,76,0.12)", text: "#b8860b", label: role };
  return (
    <span
      className="shrink-0 px-2.5 py-0.5 text-xs font-semibold rounded-full"
      style={{ background: chip.bg, color: chip.text }}
    >
      {chip.label}
    </span>
  );
}

function SuperAdminOrgCard({
  org, onManage, onSelectProject, expanded, onToggleExpand,
}: {
  org: any;
  onManage: () => void;
  onSelectProject: (id: Id<"auditProjects">) => void;
  expanded: boolean;
  onToggleExpand: () => void;
}) {
  const projects = useQuery(
    api.auditProjects.listAuditProjects,
    expanded ? { organizationId: org._id } : "skip"
  );
  const members = useQuery(
    api.organizations.listOrganizationMembers,
    expanded ? { organizationId: org._id } : "skip"
  );

  return (
    <div className="rounded-lg overflow-hidden" style={{ background: "var(--surface-container-lowest)", boxShadow: "0 2px 8px -2px rgba(0,0,0,0.25)" }}>
      <div className="px-6 py-4 flex items-center justify-between">
        <div>
          <h3 className="font-semibold text-sm" style={{ color: "var(--on-surface)" }}>{org.name}</h3>
          {org.description && <p className="text-xs mt-0.5" style={{ color: "var(--on-surface-variant)" }}>{org.description}</p>}
          <p className="text-xs mt-1" style={{ color: "var(--on-surface-variant)", opacity: 0.6 }}>
            Created {new Date(org.createdAt).toLocaleDateString()}
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            onClick={onManage}
            className="text-xs font-semibold px-3 py-1.5 rounded-lg transition-colors"
            style={{ background: "var(--surface-container-low)", color: "var(--on-surface-variant)" }}
            onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container)")}
            onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-low)")}
          >
            Manage
          </button>
          <button
            onClick={onToggleExpand}
            className="text-xs font-semibold px-3 py-1.5 rounded-lg transition-colors"
            style={{ background: "var(--surface-container-low)", color: "var(--on-surface-variant)" }}
            onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container)")}
            onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-low)")}
          >
            {expanded ? "Collapse ▲" : "Expand ▼"}
          </button>
        </div>
      </div>

      {expanded && (
        <div className="px-6 py-4 space-y-5" style={{ background: "var(--surface-container-low)", borderTop: "1px solid rgba(201,168,76,0.15)" }}>
          <div>
            <p className="text-xs uppercase tracking-widest font-bold mb-2" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
              Members ({members?.length ?? "…"})
            </p>
            <div className="flex flex-wrap gap-2">
              {members?.map((m: any) => (
                <div key={m._id} className="flex items-center gap-1.5 rounded-full px-3 py-1 text-xs" style={{ background: "var(--surface-container-lowest)", boxShadow: "0 1px 3px rgba(0,0,0,0.3)" }}>
                  <span className="font-medium" style={{ color: "var(--on-surface)" }}>{m.name || m.email}</span>
                  <RoleBadge role={m.role} />
                </div>
              ))}
              {!members && <span className="text-xs" style={{ color: "var(--on-surface-variant)" }}>Loading…</span>}
            </div>
          </div>

          <div>
            <p className="text-xs uppercase tracking-widest font-bold mb-2" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
              Projects ({projects?.length ?? "…"})
            </p>
            {projects?.length === 0 && <p className="text-xs" style={{ color: "var(--on-surface-variant)" }}>No projects yet.</p>}
            <div className="space-y-2">
              {projects?.map((p: any) => {
                const chip = statusChips[p.status] ?? { bg: "rgba(201,168,76,0.12)", text: "#b8860b" };
                return (
                  <button
                    key={p._id}
                    onClick={() => onSelectProject(p._id)}
                    className="w-full text-left flex items-center justify-between rounded-lg px-4 py-2.5 transition-all"
                    style={{ background: "var(--surface-container-lowest)", boxShadow: "0 1px 4px rgba(0,0,0,0.25)" }}
                    onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
                    onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-lowest)")}
                  >
                    <div>
                      <p className="font-semibold text-sm" style={{ color: "var(--on-surface)" }}>{p.name}</p>
                      <p className="text-xs" style={{ color: "var(--on-surface-variant)" }}>{p.clientName} · {p.auditPeriod}</p>
                    </div>
                    <div className="flex items-center gap-2">
                      <span className="text-xs font-semibold px-2.5 py-0.5 rounded-full" style={{ background: chip.bg, color: chip.text }}>
                        {p.status.replace(/_/g, " ")}
                      </span>
                      <span style={{ color: "var(--on-surface-variant)" }}>›</span>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}