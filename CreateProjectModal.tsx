import { useState } from "react";
import { useMutation } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { toast } from "sonner";

interface CreateProjectModalProps {
  organizations: Array<{ _id: Id<"organizations">; name: string; userRole: string }>;
  onClose: () => void;
  onSuccess: (projectId: Id<"auditProjects">) => void;
}

const CAN_CREATE_PROJECT_ROLES = ["partner", "admin", "manager", "super_admin"];

// Shared input style
const inputStyle = {
  background: "var(--surface-container-high)",
  color: "var(--on-surface)",
  border: "1px solid rgba(201,168,76,0.15)",
  outline: "none",
} as React.CSSProperties;

function ThemedInput({
  type = "text",
  value,
  onChange,
  placeholder,
}: {
  type?: string;
  value: string;
  onChange: (v: string) => void;
  placeholder?: string;
}) {
  return (
    <input
      type={type}
      value={value}
      onChange={e => onChange(e.target.value)}
      placeholder={placeholder}
      className="w-full px-4 py-3 rounded-lg text-sm font-medium transition-all"
      style={inputStyle}
      onFocus={e => {
        e.currentTarget.style.background = "var(--surface-container-highest)";
        e.currentTarget.style.boxShadow = "0 0 0 2px rgba(201,168,76,0.35)";
      }}
      onBlur={e => {
        e.currentTarget.style.background = "var(--surface-container-high)";
        e.currentTarget.style.boxShadow = "none";
      }}
    />
  );
}

function FieldLabel({ children }: { children: React.ReactNode }) {
  return (
    <label
      className="block text-xs uppercase tracking-widest font-bold mb-2"
      style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}
    >
      {children}
    </label>
  );
}

export function CreateProjectModal({ organizations, onClose, onSuccess }: CreateProjectModalProps) {
  const eligibleOrgs = organizations.filter(o => CAN_CREATE_PROJECT_ROLES.includes(o.userRole));

  const [formData, setFormData] = useState({
    name: "",
    clientName: "",
    auditPeriod: "",
    description: "",
    organizationId: eligibleOrgs[0]?._id ?? ("" as any),
  });
  const [isSubmitting, setIsSubmitting] = useState(false);

  const createProject = useMutation(api.auditProjects.createAuditProject);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!formData.name.trim() || !formData.clientName.trim() || !formData.auditPeriod.trim()) {
      toast.error("Please fill in all required fields");
      return;
    }
    if (!formData.organizationId) {
      toast.error("Please select an organization");
      return;
    }
    setIsSubmitting(true);
    try {
      const projectId = await createProject({
        name: formData.name.trim(),
        clientName: formData.clientName.trim(),
        auditPeriod: formData.auditPeriod.trim(),
        description: formData.description.trim() || undefined,
        organizationId: formData.organizationId as Id<"organizations">,
      });
      toast.success("Audit project created successfully");
      onSuccess(projectId);
    } catch (error: any) {
      toast.error(error.message || "Failed to create project");
    } finally {
      setIsSubmitting(false);
    }
  };

  // Backdrop click to close
  const handleBackdropClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (e.target === e.currentTarget) onClose();
  };

  if (eligibleOrgs.length === 0) {
    return (
      <div
        className="fixed inset-0 flex items-center justify-center z-50 p-4"
        style={{ background: "rgba(0,0,0,0.6)" }}
        onClick={handleBackdropClick}
      >
        <div
          className="rounded-xl p-6 w-full max-w-md"
          style={{
            background: "var(--surface-container-lowest)",
            boxShadow: "0 8px 40px rgba(0,0,0,0.5)",
            border: "1px solid rgba(201,168,76,0.15)",
          }}
        >
          <h2 className="text-xl font-bold mb-3" style={{ color: "var(--on-surface)" }}>
            Cannot Create Project
          </h2>
          <p className="text-sm" style={{ color: "var(--on-surface-variant)" }}>
            Only Partners, Admins, and Managers can create projects. Contact your
            organization's Partner or Admin to upgrade your role.
          </p>
          <button
            onClick={onClose}
            className="mt-5 w-full py-2.5 rounded-lg text-sm font-semibold transition-all"
            style={{ background: "var(--surface-container-high)", color: "var(--on-surface-variant)" }}
            onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-highest)")}
            onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
          >
            Close
          </button>
        </div>
      </div>
    );
  }

  return (
    <div
      className="fixed inset-0 flex items-center justify-center z-50 p-4"
      style={{ background: "rgba(0,0,0,0.6)" }}
      onClick={handleBackdropClick}
    >
      <div
        className="rounded-xl p-6 w-full max-w-lg"
        style={{
          background: "var(--surface-container-lowest)",
          boxShadow: "0 8px 40px rgba(0,0,0,0.5)",
          border: "1px solid rgba(201,168,76,0.15)",
        }}
      >
        {/* Modal header */}
        <div className="flex items-center justify-between mb-6">
          <h2
            className="text-xl font-bold"
            style={{ color: "var(--on-surface)", letterSpacing: "-0.01em" }}
          >
            New Audit Project
          </h2>
          <button
            onClick={onClose}
            className="w-8 h-8 flex items-center justify-center rounded-full transition-all"
            style={{ color: "var(--on-surface-variant)" }}
            onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
            onMouseLeave={e => (e.currentTarget.style.background = "transparent")}
          >
            <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M6 18L18 6M6 6l12 12" />
            </svg>
          </button>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          {/* Organization */}
          {eligibleOrgs.length > 1 ? (
            <div>
              <FieldLabel>
                Organization <span style={{ color: "var(--primary)" }}>*</span>
              </FieldLabel>
              <select
                value={formData.organizationId}
                onChange={e => setFormData({ ...formData, organizationId: e.target.value as any })}
                className="w-full px-4 py-3 rounded-lg text-sm font-medium transition-all"
                style={{
                  ...inputStyle,
                  backgroundImage: "none",
                  appearance: "auto",
                }}
                onFocus={e => (e.currentTarget.style.boxShadow = "0 0 0 2px rgba(201,168,76,0.35)")}
                onBlur={e => (e.currentTarget.style.boxShadow = "none")}
              >
                {eligibleOrgs.map(org => (
                  <option key={org._id} value={org._id}>
                    {org.name} ({org.userRole.replace(/_/g, " ")})
                  </option>
                ))}
              </select>
            </div>
          ) : (
            <div
              className="text-sm px-4 py-3 rounded-lg"
              style={{
                background: "var(--surface-container-low)",
                color: "var(--on-surface-variant)",
                border: "1px solid rgba(201,168,76,0.1)",
              }}
            >
              Organization:{" "}
              <span className="font-semibold" style={{ color: "var(--on-surface)" }}>
                {eligibleOrgs[0].name}
              </span>
            </div>
          )}

          {/* Project Name */}
          <div>
            <FieldLabel>
              Project Name <span style={{ color: "var(--primary)" }}>*</span>
            </FieldLabel>
            <ThemedInput
              value={formData.name}
              onChange={v => setFormData({ ...formData, name: v })}
              placeholder="e.g., Annual Audit 2024"
            />
          </div>

          {/* Client Name */}
          <div>
            <FieldLabel>
              Client Name <span style={{ color: "var(--primary)" }}>*</span>
            </FieldLabel>
            <ThemedInput
              value={formData.clientName}
              onChange={v => setFormData({ ...formData, clientName: v })}
              placeholder="e.g., ABC Corporation"
            />
          </div>

          {/* Audit Period */}
          <div>
            <FieldLabel>
              Audit Period <span style={{ color: "var(--primary)" }}>*</span>
            </FieldLabel>
            <ThemedInput
              value={formData.auditPeriod}
              onChange={v => setFormData({ ...formData, auditPeriod: v })}
              placeholder="e.g., Year ended December 31, 2024"
            />
          </div>

          {/* Description */}
          <div>
            <FieldLabel>
              Description{" "}
              <span style={{ color: "var(--on-surface-variant)", opacity: 0.5, textTransform: "none" }}>
                (optional)
              </span>
            </FieldLabel>
            <textarea
              value={formData.description}
              onChange={e => setFormData({ ...formData, description: e.target.value })}
              rows={2}
              placeholder="Brief description of the engagement"
              className="w-full px-4 py-3 rounded-lg text-sm font-medium transition-all resize-none"
              style={inputStyle}
              onFocus={e => {
                e.currentTarget.style.background = "var(--surface-container-highest)";
                e.currentTarget.style.boxShadow = "0 0 0 2px rgba(201,168,76,0.35)";
              }}
              onBlur={e => {
                e.currentTarget.style.background = "var(--surface-container-high)";
                e.currentTarget.style.boxShadow = "none";
              }}
            />
          </div>

          {/* Actions */}
          <div className="flex gap-3 pt-2">
            <button
              type="button"
              onClick={onClose}
              className="flex-1 py-2.5 rounded-lg text-sm font-semibold transition-all"
              style={{ background: "var(--surface-container-high)", color: "var(--on-surface-variant)" }}
              onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-highest)")}
              onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={isSubmitting}
              className="flex-1 py-2.5 rounded-lg text-sm font-semibold text-white transition-all primary-gradient disabled:opacity-50"
              style={{ boxShadow: isSubmitting ? "none" : "0 2px 12px rgba(201,168,76,0.3)" }}
            >
              {isSubmitting ? "Creating…" : "Create Project"}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}