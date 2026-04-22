import { useState } from "react";
import { useMutation, useQuery } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { TrialBalanceStep } from "./steps/TrialBalanceStep";
import { PlanningStep } from "./steps/PlanningStep";
import { BrainstormingStep } from "./steps/BrainstormingStep";
import { RiskConfirmationStep } from "./steps/RiskConfirmationStep";
import { ReportingStep } from "./steps/ReportingStep";
import { CollaboratorManagement } from "./CollaboratorManagement";
import { toast } from "sonner";

interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
}

interface AuditWorkflowProps {
  project: Project;
  onBack: () => void;
}

const STEPS = [
  { id: "trial_balance",     label: "Trial Balance",     number: 1 },
  { id: "planning",          label: "Planning",          number: 2 },
  { id: "brainstorming",     label: "Brainstorming",     number: 3 },
  { id: "risk_confirmation", label: "Risk Confirmation", number: 4 },
  { id: "reporting",         label: "Reporting",         number: 5 },
];

type StepId = "trial_balance" | "planning" | "brainstorming" | "risk_confirmation" | "reporting" | "completed";
type ActiveTab = "workflow" | "team";

export function AuditWorkflow({ project, onBack }: AuditWorkflowProps) {
  const [activeTab, setActiveTab] = useState<ActiveTab>("workflow");

  const userStep = useQuery(api.auditProjects.getUserProjectStep, { projectId: project._id });
  const setUserStep = useMutation(api.auditProjects.setUserProjectStep);

  const canManageTeam = useQuery(api.rbac.hasPermission, {
    permission: "add_collaborators",
    projectId: project._id,
  });

  const currentStepId: StepId = (userStep != null ? userStep : project.status ?? "trial_balance") as StepId;
  const currentStepIndex = Math.max(0, STEPS.findIndex(s => s.id === currentStepId));

  const handleNext = async () => {
    if (currentStepIndex < STEPS.length - 1) {
      const next = STEPS[currentStepIndex + 1];
      try {
        await setUserStep({ projectId: project._id, step: next.id as StepId });
      } catch (error: any) {
        toast.error(error.message || "Failed to move to next step");
      }
    }
  };

  const handlePrevious = async () => {
    if (currentStepIndex > 0) {
      const prev = STEPS[currentStepIndex - 1];
      try {
        await setUserStep({ projectId: project._id, step: prev.id as StepId });
      } catch (error: any) {
        toast.error(error.message || "Failed to go back");
      }
    }
  };

  const renderCurrentStep = () => {
    const stepProps = {
      project,
      onGoToPreviousStep: currentStepIndex > 0 ? handlePrevious : undefined,
      onGoToNextStep: currentStepIndex < STEPS.length - 1 ? handleNext : undefined,
    };
    switch (currentStepId) {
      case "trial_balance":    return <TrialBalanceStep {...stepProps} />;
      case "planning":         return <PlanningStep {...stepProps} />;
      case "brainstorming":    return <BrainstormingStep {...stepProps} />;
      case "risk_confirmation": return <RiskConfirmationStep {...stepProps} />;
      case "reporting":        return <ReportingStep {...stepProps} />;
      case "completed":        return <CompletedScreen onBack={onBack} project={project} />;
      default:                 return <TrialBalanceStep {...stepProps} />;
    }
  };

  if (userStep === undefined) {
    return (
      <div className="flex justify-center items-center min-h-[300px]">
        <div className="animate-spin rounded-full h-8 w-8 border-b-2" style={{ borderColor: "var(--primary)" }} />
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex items-center gap-4">
        <button
          onClick={onBack}
          className="text-sm font-semibold transition-colors"
          style={{ color: "var(--on-surface-variant)" }}
          onMouseEnter={e => (e.currentTarget.style.color = "var(--on-surface)")}
          onMouseLeave={e => (e.currentTarget.style.color = "var(--on-surface-variant)")}
        >
          ← Back to Projects
        </button>
        <div>
          <h1 className="text-2xl font-bold" style={{ color: "var(--on-surface)", letterSpacing: "-0.02em" }}>
            {project.name}
          </h1>
          <p className="text-sm" style={{ color: "var(--on-surface-variant)" }}>
            {project.clientName} · {project.auditPeriod}
          </p>
        </div>
      </div>

      {/* Tabs */}
      <div style={{ borderBottom: "1px solid rgba(201,168,76,0.2)" }}>
        <nav className="flex gap-6">
          {(["workflow", "team"] as ActiveTab[]).map((tab) => (
            <button
              key={tab}
              onClick={() => setActiveTab(tab)}
              className="pb-3 text-sm font-semibold transition-colors capitalize"
              style={{
                color: activeTab === tab ? "var(--primary)" : "var(--on-surface-variant)",
                borderBottom: activeTab === tab ? "2px solid var(--primary)" : "2px solid transparent",
              }}
            >
              {tab === "workflow" ? "Audit Workflow" : "Team Members"}
              {tab === "team" && canManageTeam && (
                <span
                  className="ml-1.5 px-1.5 py-0.5 text-xs rounded-full font-bold"
                  style={{ background: "var(--surface-container-high)", color: "var(--on-surface-variant)" }}
                >
                  Manage
                </span>
              )}
            </button>
          ))}
        </nav>
      </div>

      {activeTab === "team" ? (
        <CollaboratorManagement projectId={project._id} />
      ) : (
        <>
          {/* Progress stepper */}
          <div
            className="rounded-lg p-6"
            style={{ background: "var(--surface-container-lowest)", boxShadow: "0 2px 8px -2px rgba(0,0,0,0.25)" }}
          >
            <p className="text-xs mb-5" style={{ color: "var(--on-surface-variant)", opacity: 0.65 }}>
              Your progress — moving steps only affects your own view
            </p>

            <div className="flex items-center justify-between">
              {STEPS.map((step, index) => {
                const isDone    = index < currentStepIndex;
                const isCurrent = index === currentStepIndex;
                return (
                  <div key={step.id} className="flex items-center">
                    <div className="flex flex-col items-center">
                      {/* Circle */}
                      <div
                        className="w-10 h-10 rounded-full flex items-center justify-center text-sm font-bold transition-all"
                        style={
                          isDone
                            ? { background: "rgba(201,168,76,0.2)", color: "#e8c96d" }
                            : isCurrent
                            ? { background: "var(--on-surface)", color: "var(--surface)", boxShadow: "0 0 0 4px rgba(201,168,76,0.15)" }
                            : { background: "var(--surface-container)", color: "var(--on-surface-variant)" }
                        }
                      >
                        {isDone ? "✓" : step.number}
                      </div>
                      {/* Label */}
                      <span
                        className="text-xs mt-2 text-center font-medium"
                        style={{
                          maxWidth: "72px",
                          color: isCurrent ? "var(--on-surface)" : "var(--on-surface-variant)",
                          fontWeight: isCurrent ? 700 : 500,
                        }}
                      >
                        {step.label}
                      </span>
                    </div>
                    {/* Connector */}
                    {index < STEPS.length - 1 && (
                      <div
                        className="h-0.5 w-12 mx-3 rounded"
                        style={{ background: isDone ? "#c9a84c" : "rgba(26,47,94,0.5)" }}
                      />
                    )}
                  </div>
                );
              })}
            </div>

            <div
              className="flex justify-center mt-5 pt-4"
              style={{ borderTop: "1px solid rgba(201,168,76,0.15)" }}
            >
              <span className="text-xs font-medium" style={{ color: "var(--on-surface-variant)" }}>
                Step {currentStepIndex + 1} of {STEPS.length}
              </span>
            </div>
          </div>

          {/* Step content — untouched */}
          <div
            className="rounded-lg"
            style={{ background: "var(--surface-container-lowest)", boxShadow: "0 2px 8px -2px rgba(0,0,0,0.25)" }}
          >
            {renderCurrentStep()}
          </div>
        </>
      )}
    </div>
  );
}
// ── Completed state screen ────────────────────────────────────────────────────

function CompletedScreen({
  project,
  onBack,
}: {
  project: { name: string; clientName: string; auditPeriod: string };
  onBack: () => void;
}) {
  return (
    <div className="flex flex-col items-center justify-center py-20 text-center gap-8">
      <div
        className="w-20 h-20 rounded-full flex items-center justify-center"
        style={{ background: "rgba(22,163,74,0.15)", border: "2px solid rgba(22,163,74,0.4)" }}
      >
        <svg className="w-10 h-10" fill="none" stroke="#16a34a" viewBox="0 0 24 24">
          <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M5 13l4 4L19 7" />
        </svg>
      </div>
      <div>
        <h2
          className="text-2xl font-bold mb-2"
          style={{ color: "var(--on-surface)", letterSpacing: "-0.02em" }}
        >
          Audit Complete
        </h2>
        <p className="text-sm" style={{ color: "var(--on-surface-variant)" }}>
          <span className="font-semibold" style={{ color: "var(--on-surface)" }}>{project.name}</span>
          {" "}for{" "}
          <span className="font-semibold" style={{ color: "var(--on-surface)" }}>{project.clientName}</span>
          {" "}({project.auditPeriod}) has been marked as completed.
        </p>
      </div>
      <button
        onClick={onBack}
        className="px-6 py-2.5 rounded-lg text-sm font-semibold text-white primary-gradient transition-all"
        style={{ boxShadow: "0 2px 12px rgba(201,168,76,0.3)" }}
        onMouseEnter={e => (e.currentTarget.style.opacity = "0.9")}
        onMouseLeave={e => (e.currentTarget.style.opacity = "1")}
      >
        ← Back to Projects
      </button>
    </div>
  );
}