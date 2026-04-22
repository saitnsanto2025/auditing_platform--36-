import { useMutation, useQuery } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { toast } from "sonner";

interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
  createdAt?: number;
  _creationTime: number;
}

interface ProjectListProps {
  projects: Project[];
  onSelectProject: (projectId: Id<"auditProjects">) => void;
  userSteps: Record<string, string>;
  userHighestRole?: string | null;
}

const statusLabels: Record<string, string> = {
  trial_balance: "Trial Balance",
  planning: "Planning",
  brainstorming: "Brainstorming",
  risk_confirmation: "Risk Confirmation",
  reporting: "Reporting",
  completed: "Completed",
};

const statusChip: Record<string, { bg: string; color: string }> = {
  trial_balance:     { bg: "rgba(201,168,76,0.12)",  color: "#b8860b" },
  planning:          { bg: "rgba(201,168,76,0.18)",  color: "#9a6f00" },
  brainstorming:     { bg: "rgba(201,168,76,0.15)",  color: "#9a6f00" },
  risk_confirmation: { bg: "rgba(184,134,11,0.15)",  color: "#8a5f00" },
  reporting:         { bg: "rgba(59,130,246,0.12)",  color: "#1d4ed8" },
  completed:         { bg: "rgba(22,163,74,0.12)",   color: "#15803d" },
};

export function ProjectList({ projects, onSelectProject, userSteps, userHighestRole }: ProjectListProps) {
  const deleteProject = useMutation(api.auditProjects.deleteAuditProject);
  const canDelete = ["partner", "admin", "super_admin"].includes(userHighestRole || "");

  const handleDelete = async (e: React.MouseEvent, projectId: Id<"auditProjects">) => {
    e.stopPropagation(); // prevent opening the project
    if (!confirm("Are you sure you want to delete this project? This cannot be undone.")) return;
    try {
      await deleteProject({ projectId });
      toast.success("Project deleted successfully");
    } catch (error: any) {
      toast.error(error.message || "Failed to delete project");
    }
  };
  if (projects.length === 0) {
    return (
      <div
        className="text-center py-16 rounded-lg"
        style={{ background: "var(--surface-container-lowest)" }}
      >
        <div style={{ fontSize: "2.5rem", marginBottom: "1rem" }}>📂</div>
        <p className="text-base font-semibold" style={{ color: "var(--on-surface)" }}>
          No audit projects yet
        </p>
        <p className="text-sm mt-1" style={{ color: "var(--on-surface-variant)" }}>
          Create your first audit project to get started
        </p>
      </div>
    );
  }

  return (
    <div className="grid gap-4 md:grid-cols-2 lg:grid-cols-3">
      {projects.map((project) => {
        const displayStatus = userSteps[project._id] ?? project.status;
          const chip = statusChip[displayStatus] ?? { bg: "rgba(201,168,76,0.12)", color: "#b8860b" };
        return (
          <div
            key={project._id}
            onClick={() => onSelectProject(project._id)}
            className="rounded-lg cursor-pointer transition-all"
            style={{
              background: "var(--surface-container-lowest)",
              padding: "1.5rem",
              boxShadow: "0 2px 8px -2px rgba(0,0,0,0.25)",
            }}
            onMouseEnter={e => {
              const el = e.currentTarget as HTMLDivElement;
              el.style.background = "var(--surface-container-low)";
              el.style.boxShadow = "0 8px 24px -4px rgba(201,168,76,0.15)";
            }}
            onMouseLeave={e => {
              const el = e.currentTarget as HTMLDivElement;
              el.style.background = "var(--surface-container-lowest)";
              el.style.boxShadow = "0 2px 8px -2px rgba(0,0,0,0.25)";
            }}
          >
            {/* Card header */}
            <div className="flex justify-between items-start mb-4">
              <h3
                className="font-semibold text-base truncate pr-2"
                style={{ color: "var(--on-surface)", letterSpacing: "-0.01em" }}
              >
                {project.name}
              </h3>
              <span
                className="shrink-0 px-3 py-1 text-xs font-semibold rounded-full"
                style={{ background: chip.bg, color: chip.color }}
              >
                {statusLabels[displayStatus] ?? displayStatus}
              </span>
            </div>

            {/* Metadata rows */}
            <div className="space-y-1.5">
              {[
                { label: "Client", value: project.clientName },
                { label: "Period", value: project.auditPeriod },
                { label: "Created", value: new Date(project.createdAt || project._creationTime).toLocaleDateString() },
              ].map(({ label, value }) => (
                <div key={label} className="flex gap-1 text-sm">
                  <span className="font-medium" style={{ color: "var(--on-surface-variant)" }}>{label}:</span>
                  <span style={{ color: "var(--on-surface)" }}>{value}</span>
                </div>
              ))}
            </div>

            {/* Footer */}
            <div
              className="mt-4 pt-3 flex justify-between items-center"
              style={{ borderTop: "1px solid rgba(201,168,76,0.15)" }}
            >
              <span className="text-xs font-semibold" style={{ color: "var(--primary)" }}>
                Open →
              </span>
              {canDelete && (
                <button
                  onClick={(e) => handleDelete(e, project._id)}
                  className="text-xs font-semibold px-2 py-1 rounded transition-colors"
                  style={{ color: "#ef4444" }}
                  onMouseEnter={e => (e.currentTarget.style.background = "rgba(239,68,68,0.1)")}
                  onMouseLeave={e => (e.currentTarget.style.background = "transparent")}
                >
                  Delete
                </button>
              )}
            </div>
          </div>
        );
      })}
    </div>
  );
}