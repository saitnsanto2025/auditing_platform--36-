import { useState, useEffect } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../../convex/_generated/api";
import { Id } from "../../../convex/_generated/dataModel";
import { toast } from "sonner";

interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
}

interface BrainstormingStepProps {
  project: Project;
  onGoToPreviousStep?: () => void;
  onGoToNextStep?: () => void;
}

interface Risk {
  riskId?: Id<"riskTemplates">;
  customRisk?: string;
  description: string;
  category: string;
  severity: string;
  likelihood: "low" | "medium" | "high";
  impact: "low" | "medium" | "high";
  mitigationStrategy?: string;
}

interface BrainstormingSession {
  _id?: Id<"brainstormingSessions">;
  auditProjectId: Id<"auditProjects">;
  selectedRisks: Array<Risk & { 
    selected: boolean; 
    priority: number; 
    auditApproach: string;
    estimatedHours: number;
    assignedTo: Id<"users"> | undefined;
    notes: string;
  }>;
  sessionNotes: string;
  participantIds: Id<"users">[];
  sessionDate: string;
  completedBy?: Id<"users">;
  completedAt?: number;
}

// Audit approach suggestions for datalist autocomplete
const AUDIT_APPROACH_SUGGESTIONS = [
  "Substantive Testing",
  "Controls Testing",
  "Analytical Procedures",
  "Inquiry & Observation",
  "Combined Approach",
  "Vouching",
  "Tracing",
  "Inspection of Records",
  "Physical Examination",
  "Confirmation",
  "Reperformance",
  "Recalculation",
];

export function BrainstormingStep({ project, onGoToPreviousStep, onGoToNextStep }: BrainstormingStepProps) {
  const [sessionNotes, setSessionNotes] = useState("");
  const [selectedRiskIds, setSelectedRiskIds] = useState<Set<number>>(new Set());
  const [riskDetails, setRiskDetails] = useState<Record<number, {
    priority: number;
    auditApproach: string;
    estimatedHours: number;
    assignedTo: string;
    notes: string;
  }>>({});
  const [showOnlySelected, setShowOnlySelected] = useState(false);
  const [sortBy, setSortBy] = useState<"priority" | "severity" | "category">("priority");

  const planning = useQuery(api.auditPlanning.getPlanning, { auditProjectId: project._id });
  const brainstormingSession = useQuery(api.brainstormingSessions.getSession, { auditProjectId: project._id });
  const collaborators = useQuery(api.auditProjects.listProjectCollaborators, { projectId: project._id });
  const effectiveRole = useQuery(api.rbac.getUserEffectiveRole, { projectId: project._id });

  // Auditors have view-only access to brainstorming
  const isReadOnly = effectiveRole === "auditor";
  
  const createOrUpdateSession = useMutation(api.brainstormingSessions.createOrUpdateSession);

  // Initialize form data when brainstorming session loads
  useEffect(() => {
    if (brainstormingSession) {
      setSessionNotes(brainstormingSession.sessionNotes || "");
      
      const selectedIds = new Set<number>();
      const details: Record<number, any> = {};
      
      brainstormingSession.selectedRisks.forEach((risk, index) => {
        if (risk.selected) {
          selectedIds.add(index);
        }
        details[index] = {
          priority: risk.priority || 1,
          auditApproach: risk.auditApproach || "",
          estimatedHours: risk.estimatedHours || 0,
          assignedTo: risk.assignedTo || "",
          notes: risk.notes || "",
        };
      });
      
      setSelectedRiskIds(selectedIds);
      setRiskDetails(details);
    }
  }, [brainstormingSession]);

  const handleRiskSelection = (riskIndex: number, selected: boolean) => {
    const newSelectedIds = new Set(selectedRiskIds);
    if (selected) {
      newSelectedIds.add(riskIndex);
      if (!riskDetails[riskIndex]) {
        setRiskDetails(prev => ({
          ...prev,
          [riskIndex]: {
            priority: 1,
            auditApproach: "",
            estimatedHours: 0,
            assignedTo: "",
            notes: "",
          }
        }));
      }
    } else {
      newSelectedIds.delete(riskIndex);
    }
    setSelectedRiskIds(newSelectedIds);
  };

  const handleRiskDetailChange = (riskIndex: number, field: string, value: any) => {
    setRiskDetails(prev => ({
      ...prev,
      [riskIndex]: {
        ...prev[riskIndex],
        [field]: value,
      }
    }));
  };

  const handleSaveSession = async () => {
    if (!planning?.identifiedRisks) {
      toast.error("No risks found in planning phase");
      return;
    }

    if (selectedRiskIds.size === 0) {
      toast.error("Please select at least one risk to proceed");
      return;
    }

    try {
      const selectedRisks = planning.identifiedRisks.map((risk, index) => ({
        ...risk,
        selected: selectedRiskIds.has(index),
        priority: riskDetails[index]?.priority || 1,
        auditApproach: riskDetails[index]?.auditApproach || "",
        estimatedHours: riskDetails[index]?.estimatedHours || 0,
        assignedTo: riskDetails[index]?.assignedTo || "",
        notes: riskDetails[index]?.notes || "",
      }));

      await createOrUpdateSession({
        auditProjectId: project._id,
        selectedRisks,
        sessionNotes,
        sessionDate: new Date().toISOString().split('T')[0],
        participantIds: collaborators?.map(c => c._id) || [],
      });

      toast.success("Brainstorming session saved successfully");
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : String(error);
      toast.error(`Failed to save brainstorming session: ${errorMessage}`);
      console.error("Brainstorming session save error:", error);
    }
  };

  const handleProceedToRiskConfirmation = async () => {
    if (selectedRiskIds.size === 0) {
      toast.error("Please select at least one risk before proceeding");
      return;
    }
    await handleSaveSession();
    onGoToNextStep?.();
  };;

  const getRiskPriorityColor = (severity: string, likelihood: string, impact: string) => {
    const score = (severity === "critical" ? 4 : severity === "high" ? 3 : severity === "medium" ? 2 : 1) +
                  (likelihood === "high" ? 3 : likelihood === "medium" ? 2 : 1) +
                  (impact === "high" ? 3 : impact === "medium" ? 2 : 1);
    
    if (score >= 8) return "bg-red-100 text-red-800 border-red-200";
    if (score >= 6) return "bg-orange-100 text-orange-800 border-orange-200";
    if (score >= 4) return "bg-yellow-100 text-yellow-800 border-yellow-200";
    return "bg-green-100 text-green-800 border-green-200";
  };

  const getSortedRisks = () => {
    if (!planning?.identifiedRisks) return [];
    
    const risks = planning.identifiedRisks.map((risk, index) => ({ ...risk, index }));
    
    return risks.sort((a, b) => {
      switch (sortBy) {
        case "priority":
          const scoreA = (a.severity === "critical" ? 4 : a.severity === "high" ? 3 : a.severity === "medium" ? 2 : 1) +
                        (a.likelihood === "high" ? 3 : a.likelihood === "medium" ? 2 : 1) +
                        (a.impact === "high" ? 3 : a.impact === "medium" ? 2 : 1);
          const scoreB = (b.severity === "critical" ? 4 : b.severity === "high" ? 3 : b.severity === "medium" ? 2 : 1) +
                        (b.likelihood === "high" ? 3 : b.likelihood === "medium" ? 2 : 1) +
                        (b.impact === "high" ? 3 : b.impact === "medium" ? 2 : 1);
          return scoreB - scoreA;
        case "severity":
          const severityOrder = { critical: 4, high: 3, medium: 2, low: 1 };
          return (severityOrder[b.severity as keyof typeof severityOrder] || 0) - 
                 (severityOrder[a.severity as keyof typeof severityOrder] || 0);
        case "category":
          return a.category.localeCompare(b.category);
        default:
          return 0;
      }
    });
  };

  const filteredRisks = getSortedRisks().filter(risk => 
    !showOnlySelected || selectedRiskIds.has(risk.index)
  );

  const selectedCount = selectedRiskIds.size;
  const totalEstimatedHours = Array.from(selectedRiskIds).reduce((total, riskIndex) => {
    return total + (riskDetails[riskIndex]?.estimatedHours || 0);
  }, 0);

  return (
    <div className="p-6">
      <div className="mb-6">
        <h2 className="text-xl font-semibold text-gray-900 mb-2">
          Step 3: Brainstorming Session
        </h2>
        <p className="text-gray-600">
          Review risks with the audit manager and select manageable ones for the audit engagement.
        </p>
      </div>

      {/* Read-only banner for auditors */}
      {isReadOnly && (
        <div className="flex items-center gap-2 bg-amber-50 border border-amber-200 rounded-lg px-4 py-3 mb-6 text-amber-800 text-sm">
          <svg className="w-4 h-4 flex-shrink-0" fill="currentColor" viewBox="0 0 20 20">
            <path fillRule="evenodd" d="M5 9V7a5 5 0 0110 0v2a2 2 0 012 2v5a2 2 0 01-2 2H5a2 2 0 01-2-2v-5a2 2 0 012-2zm8-2v2H7V7a3 3 0 016 0z" clipRule="evenodd" />
          </svg>
          <span><strong>View only.</strong> You have read-only access to this brainstorming session. Contact a Manager or above to make changes.</span>
        </div>
      )}

      {/* Session Summary */}
      <div className="bg-blue-50 rounded-lg p-4 mb-6">
        <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
          <div className="text-center">
            <div className="text-2xl font-bold text-blue-600">{planning?.identifiedRisks?.length || 0}</div>
            <div className="text-sm text-blue-800">Total Risks</div>
          </div>
          <div className="text-center">
            <div className="text-2xl font-bold text-green-600">{selectedCount}</div>
            <div className="text-sm text-green-800">Selected</div>
          </div>
          <div className="text-center">
            <div className="text-2xl font-bold text-orange-600">{totalEstimatedHours}</div>
            <div className="text-sm text-orange-800">Est. Hours</div>
          </div>
          <div className="text-center">
            <div className="text-2xl font-bold text-purple-600">{collaborators?.length || 0}</div>
            <div className="text-sm text-purple-800">Participants</div>
          </div>
        </div>
      </div>

      {/* Controls */}
      <div className="flex flex-wrap gap-4 mb-6">
        <div className="flex items-center gap-2">
          <label className="text-sm font-medium text-gray-700">Sort by:</label>
          <select
            value={sortBy}
            onChange={(e) => setSortBy(e.target.value as any)}
            disabled={isReadOnly}
            className="px-3 py-1 border border-gray-300 rounded-md text-sm focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
          >
            <option value="priority">Risk Priority</option>
            <option value="severity">Severity</option>
            <option value="category">Category</option>
          </select>
        </div>
        
        <label className="flex items-center gap-2 text-sm">
          <input
            type="checkbox"
            checked={showOnlySelected}
            onChange={(e) => setShowOnlySelected(e.target.checked)}
            disabled={isReadOnly}
            className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 disabled:cursor-not-allowed"
          />
          Show only selected risks
        </label>
      </div>

      {/* Risks List */}
      <div className="space-y-4 mb-6">
        {filteredRisks.map((risk) => (
          <div
            key={risk.index}
            className={`border rounded-lg p-4 transition-all ${
              selectedRiskIds.has(risk.index)
                ? "border-blue-300 bg-blue-50"
                : "border-gray-200 bg-white hover:border-gray-300"
            }`}
          >
            <div className="flex items-start gap-4">
              <input
                type="checkbox"
                checked={selectedRiskIds.has(risk.index)}
                onChange={(e) => handleRiskSelection(risk.index, e.target.checked)}
                disabled={isReadOnly}
                className="mt-1 rounded border-gray-300 text-blue-600 focus:ring-blue-500 disabled:cursor-not-allowed disabled:opacity-50"
              />
              
              <div className="flex-1">
                <div className="flex justify-between items-start mb-2">
                  <h4 className="font-medium text-gray-900">{risk.description}</h4>
                  <span className={`px-2 py-1 text-xs rounded border ${getRiskPriorityColor(risk.severity, risk.likelihood, risk.impact)}`}>
                    {risk.severity} priority
                  </span>
                </div>
                
                <div className="grid grid-cols-3 gap-4 text-sm text-gray-600 mb-3">
                  <div><strong>Category:</strong> {risk.category}</div>
                  <div><strong>Likelihood:</strong> {risk.likelihood}</div>
                  <div><strong>Impact:</strong> {risk.impact}</div>
                </div>
                
                {risk.mitigationStrategy && (
                  <div className="text-sm text-gray-600 mb-3">
                    <strong>Mitigation:</strong> {risk.mitigationStrategy}
                  </div>
                )}

                {/* Risk Details Form - shown only for selected risks */}
                {selectedRiskIds.has(risk.index) && (
                  <div className="mt-4 p-4 bg-white rounded border border-blue-200">
                    <h5 className="font-medium text-gray-900 mb-3">Audit Planning Details</h5>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">

                      {/* Priority */}
                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Priority (1-5)
                        </label>
                        <select
                          value={riskDetails[risk.index]?.priority || 1}
                          onChange={(e) => handleRiskDetailChange(risk.index, "priority", parseInt(e.target.value))}
                          disabled={isReadOnly}
                          className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
                        >
                          <option value={1}>1 - Lowest</option>
                          <option value={2}>2 - Low</option>
                          <option value={3}>3 - Medium</option>
                          <option value={4}>4 - High</option>
                          <option value={5}>5 - Highest</option>
                        </select>
                      </div>

                      {/* Estimated Hours */}
                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Estimated Hours
                        </label>
                        <input
                          type="text"
                          inputMode="decimal"
                          min="0"
                          value={riskDetails[risk.index]?.estimatedHours || ""}
                          onChange={(e) => handleRiskDetailChange(risk.index, "estimatedHours", parseInt(e.target.value) || 0)}
                          disabled={isReadOnly}
                          className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
                          placeholder="0"
                        />
                      </div>

                      {/* Assigned To */}
                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Assigned To
                        </label>
                        <select
                          value={riskDetails[risk.index]?.assignedTo || ""}
                          onChange={(e) => handleRiskDetailChange(risk.index, "assignedTo", e.target.value)}
                          disabled={isReadOnly}
                          className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
                        >
                          <option value="">— Select team member —</option>
                          {collaborators?.map((collaborator) => (
                            <option key={collaborator._id} value={collaborator._id}>
                              {collaborator.name || collaborator.email || "Unknown"}
                              {" · "}
                              {collaborator.role?.replace(/_/g, " ")}
                            </option>
                          ))}
                        </select>
                        {(!collaborators || collaborators.length === 0) && (
                          <p className="text-xs text-amber-600 mt-1">
                            No team members on this project yet. Go to the Team Members tab to add them first.
                          </p>
                        )}
                      </div>

                      {/* Audit Approach - now a free-text input with suggestions */}
                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Audit Approach
                        </label>
                        <input
                          type="text"
                          value={riskDetails[risk.index]?.auditApproach || ""}
                          onChange={(e) => handleRiskDetailChange(risk.index, "auditApproach", e.target.value)}
                          disabled={isReadOnly}
                          className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
                          placeholder="e.g., Substantive Testing, Vouching..."
                          list={isReadOnly ? undefined : `audit-approaches-${risk.index}`}
                        />
                        {/* Datalist provides suggestions while still allowing free text */}
                        {!isReadOnly && (
                          <datalist id={`audit-approaches-${risk.index}`}>
                            {AUDIT_APPROACH_SUGGESTIONS.map((approach) => (
                              <option key={approach} value={approach} />
                            ))}
                          </datalist>
                        )}
                        {!isReadOnly && (
                          <p className="text-xs text-gray-500 mt-1">
                            Type freely or pick a suggestion
                          </p>
                        )}
                      </div>

                    </div>

                    {/* Additional Notes */}
                    <div className="mt-4">
                      <label className="block text-sm font-medium text-gray-700 mb-1">
                        Additional Notes
                      </label>
                      <textarea
                        value={riskDetails[risk.index]?.notes || ""}
                        onChange={(e) => handleRiskDetailChange(risk.index, "notes", e.target.value)}
                        disabled={isReadOnly}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
                        rows={2}
                        placeholder="Additional notes about this risk assessment..."
                      />
                    </div>
                  </div>
                )}
              </div>
            </div>
          </div>
        ))}

        {filteredRisks.length === 0 && (
          <div className="text-center py-8 text-gray-500">
            {showOnlySelected 
              ? "No risks selected yet. Uncheck 'Show only selected risks' to see all available risks."
              : "No risks found in the planning phase. Please go back and add risks first."
            }
          </div>
        )}
      </div>

      {/* Session Notes */}
      <div className="bg-gray-50 rounded-lg p-4 mb-6">
        <h3 className="font-medium text-gray-900 mb-3">Session Notes</h3>
        <textarea
          value={sessionNotes}
          onChange={(e) => setSessionNotes(e.target.value)}
          disabled={isReadOnly}
          className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-gray-100 disabled:text-gray-500 disabled:cursor-not-allowed"
          rows={4}
          placeholder="Record key discussions, decisions, and insights from the brainstorming session..."
        />
      </div>

      {/* Action Buttons — hidden for auditors (view only) */}
      {!isReadOnly && (
        <div className="flex gap-4 mb-6">
          <button
            onClick={handleSaveSession}
            className="bg-blue-600 text-white px-6 py-2 rounded-lg hover:bg-blue-700 transition-colors"
          >
            Save Session
          </button>
        </div>
      )}

      {/* Navigation Buttons */}
      <div className="mt-8 flex justify-between">
        {onGoToPreviousStep && (
          <button
            onClick={onGoToPreviousStep}
            className="bg-gray-600 text-white px-6 py-3 rounded-lg hover:bg-gray-700 transition-colors"
          >
            ← Back to Planning
          </button>
        )}
        <div className="ml-auto">
          {isReadOnly ? (
            <button
              onClick={onGoToNextStep}
              className="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700 transition-colors"
            >
              Proceed to Risk Confirmation →
            </button>
          ) : (
            <button
              onClick={handleProceedToRiskConfirmation}
              disabled={selectedRiskIds.size === 0}
              className="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700 transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
            >
              Proceed to Risk Confirmation →
            </button>
          )}
        </div>
      </div>
    </div>
  );
}