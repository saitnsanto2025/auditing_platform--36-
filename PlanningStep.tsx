import { useState, useEffect } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../../convex/_generated/api";
import { Id } from "../../../convex/_generated/dataModel";
import { toast } from "sonner";
import { DocumentUpload } from "../DocumentUpload";

interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
}

interface PlanningStepProps {
  project: Project;
  onGoToPreviousStep?: () => void;
  onGoToNextStep?: () => void;
}

const riskCategories = [
  "Financial Reporting",
  "Revenue Recognition", 
  "Inventory Valuation",
  "Cash Management",
  "Accounts Receivable",
  "Fixed Assets",
  "Payroll",
  "Compliance",
  "IT Controls",
  "Management Override"
];

const severityLevels = ["low", "medium", "high", "critical"];
const likelihoodLevels = ["low", "medium", "high"];
const impactLevels = ["low", "medium", "high"];

export function PlanningStep({ project, onGoToPreviousStep, onGoToNextStep }: PlanningStepProps) {
  const [activeTab, setActiveTab] = useState("risks");
  const [newRisk, setNewRisk] = useState({
    description: "",
    category: "",
    severity: "medium" as const,
    likelihood: "medium" as const,
    impact: "medium" as const,
    mitigationStrategy: "",
  });
  const [newInterview, setNewInterview] = useState({
    seniorName: "",
    position: "",
    interviewDate: "",
    informationObtained: "",
    risksCovered: [] as string[],
  });
  const [newTimetableEntry, setNewTimetableEntry] = useState({
    teamMember: "",
    role: "",
    startDate: "",
    endDate: "",
    responsibilities: "",
    estimatedHours: "",
    userId: "", // Add userId field
  });
  const [newDocument, setNewDocument] = useState("");
  const [resources, setResources] = useState("");
  const [balanceSheetRefs, setBalanceSheetRefs] = useState<string[]>([]);
  const [newBalanceSheetRef, setNewBalanceSheetRef] = useState("");
  const [showTrialBalanceSelector, setShowTrialBalanceSelector] = useState(false);
  const [editingTimetableIndex, setEditingTimetableIndex] = useState<number | null>(null);
  const [editingTimetableEntry, setEditingTimetableEntry] = useState({
    teamMember: "",
    role: "",
    startDate: "",
    endDate: "",
    responsibilities: "",
    estimatedHours: "",
    userId: "",
  });

  const planning = useQuery(api.auditPlanning.getPlanning, { auditProjectId: project._id });
  const loggedInUser = useQuery(api.auth.loggedInUser);
  const riskTemplates = useQuery(api.riskTemplates.getRiskTemplates, {});
  const collaborators = useQuery(api.auditProjects.listProjectCollaborators, { projectId: project._id });
  const trialBalanceEntries = useQuery(api.trialBalance.getEntries, { auditProjectId: project._id });
  // Use RBAC-aware role query
  const userProjectRole = useQuery(api.auditPlanning.getCurrentUserProjectRole, { auditProjectId: project._id });
  
  const createOrUpdatePlanning = useMutation(api.auditPlanning.createOrUpdatePlanning);
  const addRisk = useMutation(api.auditPlanning.addRisk);
  const addSeniorInterview = useMutation(api.auditPlanning.addSeniorInterview);
  const addTimetableEntry = useMutation(api.auditPlanning.addTimetableEntry);
  const updateDocumentStatus = useMutation(api.auditPlanning.updateDocumentStatus);

  // Initialize form data when planning loads
  useEffect(() => {
    if (planning) {
      setResources(planning.availableResources || "");
      setBalanceSheetRefs(planning.balanceSheetReferences || []);
    }
  }, [planning]);

  const handleAddRisk = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newRisk.description.trim() || !newRisk.category) {
      toast.error("Please fill in risk description and category");
      return;
    }

    try {
      await addRisk({
        auditProjectId: project._id,
        description: newRisk.description,
        category: newRisk.category,
        severity: newRisk.severity,
        likelihood: newRisk.likelihood,
        impact: newRisk.impact,
        mitigationStrategy: newRisk.mitigationStrategy || undefined,
      });

      setNewRisk({
        description: "",
        category: "",
        severity: "medium",
        likelihood: "medium",
        impact: "medium",
        mitigationStrategy: "",
      });
      toast.success("Risk added successfully");
    } catch (error) {
      toast.error("Failed to add risk");
      console.error(error);
    }
  };

  const handleAddFromTemplate = async (template: any) => {
    try {
      await addRisk({
        auditProjectId: project._id,
        riskId: template._id,
        description: template.description,
        category: template.category,
        severity: template.severity,
        likelihood: "medium",
        impact: "medium",
      });
      toast.success("Risk template added successfully");
    } catch (error) {
      toast.error("Failed to add risk template");
      console.error(error);
    }
  };

  const handleAddInterview = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newInterview.seniorName.trim() || !newInterview.position.trim()) {
      toast.error("Please fill in senior name and position");
      return;
    }

    try {
      await addSeniorInterview({
        auditProjectId: project._id,
        seniorName: newInterview.seniorName,
        position: newInterview.position,
        interviewDate: newInterview.interviewDate,
        informationObtained: newInterview.informationObtained,
        risksCovered: newInterview.risksCovered,
      });

      setNewInterview({
        seniorName: "",
        position: "",
        interviewDate: "",
        informationObtained: "",
        risksCovered: [],
      });
      toast.success("Interview added successfully");
    } catch (error) {
      toast.error("Failed to add interview");
      console.error(error);
    }
  };

  const handleAddTimetableEntry = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!canManageTimetable) {
      toast.error("Only managers can add timetable entries");
      return;
    }
    if (!newTimetableEntry.teamMember.trim() || !newTimetableEntry.role.trim()) {
      toast.error("Please fill in team member and role");
      return;
    }
    if (!newTimetableEntry.userId) {
      toast.error("Please select an assigned user");
      return;
    }

    try {
      await addTimetableEntry({
        auditProjectId: project._id,
        teamMember: newTimetableEntry.teamMember,
        role: newTimetableEntry.role,
        startDate: newTimetableEntry.startDate,
        endDate: newTimetableEntry.endDate,
        responsibilities: newTimetableEntry.responsibilities,
        estimatedHours: newTimetableEntry.estimatedHours ? parseFloat(newTimetableEntry.estimatedHours) : undefined,
        userId: newTimetableEntry.userId as Id<"users">,
      });

      setNewTimetableEntry({
        teamMember: "",
        role: "",
        startDate: "",
        endDate: "",
        responsibilities: "",
        estimatedHours: "",
        userId: "",
      });
      toast.success("Timetable entry added successfully");
    } catch (error) {
      toast.error("Failed to add timetable entry");
      console.error(error);
    }
  };

  const handleSaveResources = async () => {
    if (!planning) {
      toast.error("Please create planning first");
      return;
    }

    try {
      await createOrUpdatePlanning({
        auditProjectId: project._id,
        identifiedRisks: planning.identifiedRisks,
        availableResources: resources,
        balanceSheetReferences: balanceSheetRefs,
        seniorInterviews: planning.seniorInterviews || [],
        auditTimetable: planning.auditTimetable || [],
        requiredDocuments: planning.requiredDocuments || [],
        obtainedDocuments: planning.obtainedDocuments || [],
      });
      toast.success("Resources updated successfully");
    } catch (error) {
      toast.error("Failed to update resources");
      console.error(error);
    }
  };

  const handleAddBalanceSheetRef = () => {
    if (newBalanceSheetRef.trim() && !balanceSheetRefs.includes(newBalanceSheetRef.trim())) {
      setBalanceSheetRefs([...balanceSheetRefs, newBalanceSheetRef.trim()]);
      setNewBalanceSheetRef("");
    }
  };

  const handleAddTrialBalanceRef = (accountName: string) => {
    if (!balanceSheetRefs.includes(accountName)) {
      setBalanceSheetRefs([...balanceSheetRefs, accountName]);
      setShowTrialBalanceSelector(false);
      toast.success(`Added ${accountName} to balance sheet references`);
    } else {
      toast.info(`${accountName} is already in references`);
    }
  };

  const handleRemoveBalanceSheetRef = (index: number) => {
    setBalanceSheetRefs(balanceSheetRefs.filter((_, i) => i !== index));
  };

  const handleProceedToBrainstorming = () => {
    if (!planning || planning.identifiedRisks.length === 0) {
      toast.error("Please identify at least one risk before proceeding");
      return;
    }
    onGoToNextStep?.();
  };;

  const handleEditTimetableEntry = (index: number, entry: any) => {
    if (!canEditTimetableEntry(entry)) {
      if (isTimetableEntryLockedForAuditor(entry)) {
        toast.error("Your timetable entry is locked because its end date has been reached");
      } else {
        toast.error("You are not allowed to edit this timetable entry");
      }
      return;
    }

    setEditingTimetableIndex(index);
    setEditingTimetableEntry({
      teamMember: entry.teamMember || "",
      role: entry.role || "",
      startDate: entry.startDate || "",
      endDate: entry.endDate || "",
      responsibilities: entry.responsibilities || "",
      estimatedHours: entry.estimatedHours !== undefined && entry.estimatedHours !== null ? String(entry.estimatedHours) : "",
      userId: entry.userId || "",
    });
  };

  const handleCancelTimetableEdit = () => {
    setEditingTimetableIndex(null);
    setEditingTimetableEntry({
      teamMember: "",
      role: "",
      startDate: "",
      endDate: "",
      responsibilities: "",
      estimatedHours: "",
      userId: "",
    });
  };

  const handleSaveTimetableEdit = async () => {
    if (editingTimetableIndex === null || !planning) return;
    if (!editingTimetableEntry.teamMember.trim() || !editingTimetableEntry.role.trim()) {
      toast.error("Team member and role are required");
      return;
    }
    const targetEntry = planning.auditTimetable?.[editingTimetableIndex];
    if (!targetEntry || !canEditTimetableEntry(targetEntry)) {
      toast.error("You are not allowed to update this timetable entry");
      return;
    }

    try {
      const updatedTimetable = [...(planning.auditTimetable || [])];
      updatedTimetable[editingTimetableIndex] = {
        ...updatedTimetable[editingTimetableIndex],
        teamMember: editingTimetableEntry.teamMember,
        role: editingTimetableEntry.role,
        startDate: editingTimetableEntry.startDate,
        endDate: editingTimetableEntry.endDate,
        responsibilities: editingTimetableEntry.responsibilities,
        estimatedHours: editingTimetableEntry.estimatedHours ? parseFloat(editingTimetableEntry.estimatedHours) : undefined,
        userId: editingTimetableEntry.userId ? editingTimetableEntry.userId as Id<"users"> : undefined,
      };

      await createOrUpdatePlanning({
        auditProjectId: project._id,
        identifiedRisks: planning.identifiedRisks || [],
        availableResources: planning.availableResources || "",
        balanceSheetReferences: planning.balanceSheetReferences || [],
        seniorInterviews: planning.seniorInterviews || [],
        auditTimetable: updatedTimetable,
        requiredDocuments: planning.requiredDocuments || [],
        obtainedDocuments: planning.obtainedDocuments || [],
      });

      toast.success("Timetable entry updated successfully");
      handleCancelTimetableEdit();
    } catch (error) {
      toast.error("Failed to update timetable entry");
      console.error(error);
    }
  };

  const getRiskPriorityColor = (severity: string, likelihood: string, impact: string) => {
    const score = (severity === "critical" ? 4 : severity === "high" ? 3 : severity === "medium" ? 2 : 1) +
                  (likelihood === "high" ? 3 : likelihood === "medium" ? 2 : 1) +
                  (impact === "high" ? 3 : impact === "medium" ? 2 : 1);
    
    if (score >= 8) return "bg-red-100 text-red-800";
    if (score >= 6) return "bg-orange-100 text-orange-800";
    if (score >= 4) return "bg-yellow-100 text-yellow-800";
    return "bg-green-100 text-green-800";
  };

  const getAccountTypeColor = (accountType: string) => {
    switch (accountType) {
      case "asset":
        return "bg-blue-100 text-blue-800";
      case "liability":
        return "bg-red-100 text-red-800";
      case "equity":
        return "bg-purple-100 text-purple-800";
      case "revenue":
        return "bg-green-100 text-green-800";
      case "operating_expense":
        return "bg-orange-100 text-orange-800";
      case "administrative_expense":
        return "bg-yellow-100 text-yellow-800";
      default:
        return "bg-gray-100 text-gray-800";
    }
  };

  const formatAccountType = (accountType: string) => {
    return accountType.replace(/_/g, ' ').replace(/\b\w/g, l => l.toUpperCase());
  };

  const formatCurrency = (amount: number | undefined) => {
    if (amount === undefined || amount === null) return "-";
    return new Intl.NumberFormat('en-US', {
      style: 'currency',
      currency: 'USD',
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(amount);
  };

  const currentUserId = loggedInUser?._id;
  // Use RBAC-aware role from server — falls back gracefully while loading
  const currentRole = (userProjectRole?.role as string) || "auditor";
  const isManagerLike = userProjectRole?.isManagerLike ?? false;
  const isAuditor = userProjectRole?.isAuditor ?? true;
  // Auditors are view-only in planning; Manager and above can edit
  const canEditPlanning = userProjectRole?.canEditPlanning ?? false;
  const canManageTimetable = isManagerLike;
  const hasEndDateReached = (endDate?: string) => {
    if (!endDate) return false;
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const parsedEndDate = new Date(`${endDate}T00:00:00`);
    if (Number.isNaN(parsedEndDate.getTime())) return false;
    return today >= parsedEndDate;
  };
  const isTimetableEntryLockedForAuditor = (entry: any) =>
    isAuditor && currentUserId && entry?.userId === currentUserId && hasEndDateReached(entry?.endDate);
  // Auditors cannot edit any timetable entry — not their own, not anyone else's
  const canEditTimetableEntry = (entry: any) => {
    if (isAuditor) return false;
    return isManagerLike;
  };

  const tabs = [
    { id: "risks", label: "Risk Identification", count: planning?.identifiedRisks?.length || 0 },
    { id: "interviews", label: "Senior Interviews", count: planning?.seniorInterviews?.length || 0 },
    { id: "timetable", label: "Audit Timetable", count: planning?.auditTimetable?.length || 0 },
    { id: "resources", label: "Resources & References" },
    { id: "documents", label: "Documents" },
  ];

  return (
    <div className="p-6">
      <div className="mb-6">
        <h2 className="text-xl font-semibold text-gray-900 mb-2">
          Step 2: Audit Planning
        </h2>
        <p className="text-gray-600">
          Identify risks, conduct senior interviews, plan the audit timetable, and manage required documents.
        </p>
      </div>

      {/* Tab Navigation */}
      <div className="border-b border-gray-200 mb-6">
        <nav className="-mb-px flex space-x-8">
          {tabs.map((tab) => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id)}
              className={`py-2 px-1 border-b-2 font-medium text-sm ${
                activeTab === tab.id
                  ? "border-blue-500 text-blue-600"
                  : "border-transparent text-gray-500 hover:text-gray-700 hover:border-gray-300"
              }`}
            >
              {tab.label}
              {tab.count !== undefined && (
                <span className="ml-2 bg-gray-100 text-gray-600 py-0.5 px-2 rounded-full text-xs">
                  {tab.count}
                </span>
              )}
            </button>
          ))}
        </nav>
      </div>

      {/* Risk Identification Tab */}
      {activeTab === "risks" && (
        <div className="space-y-6">
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
            {/* Add Custom Risk */}
            <div className="bg-gray-50 rounded-lg p-4">
              <h3 className="font-medium text-gray-900 mb-4">Add Custom Risk</h3>
              <form onSubmit={handleAddRisk} className="space-y-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Risk Description
                  </label>
                  <textarea
                    value={newRisk.description}
                    onChange={(e) => setNewRisk({ ...newRisk, description: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    rows={3}
                    placeholder="Describe the identified risk..."
                  />
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Category
                    </label>
                    <select
                      value={newRisk.category}
                      onChange={(e) => setNewRisk({ ...newRisk, category: e.target.value })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="">Select category</option>
                      {riskCategories.map((category) => (
                        <option key={category} value={category}>
                          {category}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Severity
                    </label>
                    <select
                      value={newRisk.severity}
                      onChange={(e) => setNewRisk({ ...newRisk, severity: e.target.value as any })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      {severityLevels.map((level) => (
                        <option key={level} value={level}>
                          {level.charAt(0).toUpperCase() + level.slice(1)}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Likelihood
                    </label>
                    <select
                      value={newRisk.likelihood}
                      onChange={(e) => setNewRisk({ ...newRisk, likelihood: e.target.value as any })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      {likelihoodLevels.map((level) => (
                        <option key={level} value={level}>
                          {level.charAt(0).toUpperCase() + level.slice(1)}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Impact
                    </label>
                    <select
                      value={newRisk.impact}
                      onChange={(e) => setNewRisk({ ...newRisk, impact: e.target.value as any })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      {impactLevels.map((level) => (
                        <option key={level} value={level}>
                          {level.charAt(0).toUpperCase() + level.slice(1)}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Mitigation Strategy (Optional)
                  </label>
                  <textarea
                    value={newRisk.mitigationStrategy}
                    onChange={(e) => setNewRisk({ ...newRisk, mitigationStrategy: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    rows={2}
                    placeholder="How will this risk be mitigated?"
                  />
                </div>

                <button
                  type="submit"
                  className="w-full bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Add Risk
                </button>
              </form>
            </div>

            {/* Risk Templates */}
            <div className="bg-gray-50 rounded-lg p-4">
              <h3 className="font-medium text-gray-900 mb-4">Risk Templates</h3>
              <div className="space-y-3 max-h-96 overflow-y-auto">
                {riskTemplates?.map((template) => (
                  <div key={template._id} className="bg-white p-3 rounded border">
                    <div className="flex justify-between items-start mb-2">
                      <h4 className="font-medium text-sm text-gray-900">{template.name}</h4>
                      <span className={`px-2 py-1 text-xs rounded ${
                        template.severity === "critical" ? "bg-red-100 text-red-800" :
                        template.severity === "high" ? "bg-orange-100 text-orange-800" :
                        template.severity === "medium" ? "bg-yellow-100 text-yellow-800" :
                        "bg-green-100 text-green-800"
                      }`}>
                        {template.severity}
                      </span>
                    </div>
                    <p className="text-xs text-gray-600 mb-2">{template.description}</p>
                    <div className="flex justify-between items-center">
                      <span className="text-xs text-gray-500">{template.category}</span>
                      <button
                        onClick={() => handleAddFromTemplate(template)}
                        className="text-blue-600 hover:text-blue-800 text-xs font-medium"
                      >
                        Add to Project
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* Identified Risks List */}
          <div>
            <h3 className="font-medium text-gray-900 mb-4">Identified Risks</h3>
            <div className="space-y-3">
              {planning?.identifiedRisks?.map((risk, index) => (
                <div key={index} className="bg-white border rounded-lg p-4">
                  <div className="flex justify-between items-start mb-2">
                    <h4 className="font-medium text-gray-900">{risk.description}</h4>
                    <span className={`px-2 py-1 text-xs rounded ${getRiskPriorityColor(risk.severity, risk.likelihood, risk.impact)}`}>
                      {risk.severity} priority
                    </span>
                  </div>
                  <div className="grid grid-cols-3 gap-4 text-sm text-gray-600 mb-2">
                    <div>Category: {risk.category}</div>
                    <div>Likelihood: {risk.likelihood}</div>
                    <div>Impact: {risk.impact}</div>
                  </div>
                  {risk.mitigationStrategy && (
                    <div className="text-sm text-gray-600">
                      <strong>Mitigation:</strong> {risk.mitigationStrategy}
                    </div>
                  )}
                </div>
              ))}
              {(!planning?.identifiedRisks || planning.identifiedRisks.length === 0) && (
                <div className="text-center py-8 text-gray-500">
                  No risks identified yet. Add risks using the form above or select from templates.
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Senior Interviews Tab */}
      {activeTab === "interviews" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Add Senior Interview</h3>
            <form onSubmit={handleAddInterview} className="space-y-4">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Senior Name
                  </label>
                  <input
                    type="text"
                    value={newInterview.seniorName}
                    onChange={(e) => setNewInterview({ ...newInterview, seniorName: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="e.g., John Smith"
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Position
                  </label>
                  <input
                    type="text"
                    value={newInterview.position}
                    onChange={(e) => setNewInterview({ ...newInterview, position: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="e.g., CFO, Controller"
                  />
                </div>
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Interview Date
                </label>
                <input
                  type="date"
                  value={newInterview.interviewDate}
                  onChange={(e) => setNewInterview({ ...newInterview, interviewDate: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Information Obtained
                </label>
                <textarea
                  value={newInterview.informationObtained}
                  onChange={(e) => setNewInterview({ ...newInterview, informationObtained: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  rows={4}
                  placeholder="Key information and insights from the interview..."
                />
              </div>

              <button
                type="submit"
                className="bg-blue-600 text-white px-6 py-2 rounded-md hover:bg-blue-700 transition-colors"
              >
                Add Interview
              </button>
            </form>
          </div>

          {/* Interviews List */}
          <div>
            <h3 className="font-medium text-gray-900 mb-4">Conducted Interviews</h3>
            <div className="space-y-4">
              {planning?.seniorInterviews?.map((interview, index) => (
                <div key={index} className="bg-white border rounded-lg p-4">
                  <div className="flex justify-between items-start mb-3">
                    <div>
                      <h4 className="font-medium text-gray-900">{interview.seniorName}</h4>
                      <p className="text-sm text-gray-600">{interview.position}</p>
                    </div>
                    <span className="text-sm text-gray-500">
                      {interview.interviewDate ? new Date(interview.interviewDate).toLocaleDateString() : "No date"}
                    </span>
                  </div>
                  <div className="text-sm text-gray-700">
                    <strong>Information Obtained:</strong>
                    <p className="mt-1">{interview.informationObtained}</p>
                  </div>
                </div>
              ))}
              {(!planning?.seniorInterviews || planning.seniorInterviews.length === 0) && (
                <div className="text-center py-8 text-gray-500">
                  No interviews conducted yet. Add interviews using the form above.
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Audit Timetable Tab */}
      {activeTab === "timetable" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Timetable Access Rules</h3>
            <p className="text-sm text-gray-700">
              Managers can edit any timetable entry. Auditors can only edit their own assigned entry and are
              automatically locked out once that entry end date is reached.
            </p>
          </div>

          {canManageTimetable && (
            <div className="bg-gray-50 rounded-lg p-4">
              <h3 className="font-medium text-gray-900 mb-4">Add Timetable Entry</h3>
              <form onSubmit={handleAddTimetableEntry} className="space-y-4">
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Assigned User
                    </label>
                    <select
                      value={newTimetableEntry.userId}
                      onChange={(e) => {
                        const selectedId = e.target.value;
                        const selectedCollaborator = collaborators?.find((c) => c._id === selectedId);
                        const selectedName = selectedCollaborator?.name || selectedCollaborator?.email || "";
                        const selectedRole = selectedCollaborator?.role || "";
                        setNewTimetableEntry({
                          ...newTimetableEntry,
                          userId: selectedId,
                          teamMember: selectedName || newTimetableEntry.teamMember,
                          role: selectedRole || newTimetableEntry.role,
                        });
                      }}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="">Select user</option>
                      {(collaborators || []).map((collab) => (
                        <option key={collab._id} value={collab._id}>
                          {collab.name || collab.email || "Unknown User"} ({collab.role})
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Team Member
                    </label>
                    <input
                      type="text"
                      value={newTimetableEntry.teamMember}
                      onChange={(e) => setNewTimetableEntry({ ...newTimetableEntry, teamMember: e.target.value })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                      placeholder="e.g., Jane Doe"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Role
                    </label>
                    <input
                      type="text"
                      value={newTimetableEntry.role}
                      onChange={(e) => setNewTimetableEntry({ ...newTimetableEntry, role: e.target.value })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                      placeholder="e.g., Senior Auditor, Manager"
                    />
                  </div>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Start Date
                    </label>
                    <input
                      type="date"
                      value={newTimetableEntry.startDate}
                      onChange={(e) => setNewTimetableEntry({ ...newTimetableEntry, startDate: e.target.value })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      End Date
                    </label>
                    <input
                      type="date"
                      value={newTimetableEntry.endDate}
                      onChange={(e) => setNewTimetableEntry({ ...newTimetableEntry, endDate: e.target.value })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>

                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">
                      Estimated Hours
                    </label>
                    <input
                      type="text"

                      inputMode="decimal"
                      value={newTimetableEntry.estimatedHours}
                      onChange={(e) => setNewTimetableEntry({ ...newTimetableEntry, estimatedHours: e.target.value })}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                      placeholder="40"
                    />
                  </div>
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Responsibilities
                  </label>
                  <textarea
                    value={newTimetableEntry.responsibilities}
                    onChange={(e) => setNewTimetableEntry({ ...newTimetableEntry, responsibilities: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    rows={3}
                    placeholder="Describe the responsibilities and tasks..."
                  />
                </div>

                <button
                  type="submit"
                  className="bg-blue-600 text-white px-6 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Add to Timetable
                </button>
              </form>
            </div>
          )}

          {/* Timetable List */}
          <div>
            <h3 className="font-medium text-gray-900 mb-4">Audit Timetable</h3>
            <div className="overflow-x-auto">
              <table className="w-full border border-gray-300">
                <thead className="bg-gray-50">
                  <tr>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">Team Member</th>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">Role</th>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">Start Date</th>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">End Date</th>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">Hours</th>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">Responsibilities</th>
                    <th className="px-4 py-3 text-left text-sm font-medium text-gray-900 border-b">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {planning?.auditTimetable?.map((entry, index) => (
                    <tr key={index} className="border-b hover:bg-gray-50">
                      <td className="px-4 py-3 text-sm text-gray-900">
                        {editingTimetableIndex === index ? (
                          isManagerLike ? (
                            <input
                              type="text"
                              value={editingTimetableEntry.teamMember}
                              onChange={(e) => setEditingTimetableEntry({ ...editingTimetableEntry, teamMember: e.target.value })}
                              className="w-full px-2 py-1 border border-gray-300 rounded"
                            />
                          ) : (
                            entry.teamMember
                          )
                        ) : entry.teamMember}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-600">
                        {editingTimetableIndex === index ? (
                          isManagerLike ? (
                            <input
                              type="text"
                              value={editingTimetableEntry.role}
                              onChange={(e) => setEditingTimetableEntry({ ...editingTimetableEntry, role: e.target.value })}
                              className="w-full px-2 py-1 border border-gray-300 rounded"
                            />
                          ) : (
                            entry.role
                          )
                        ) : entry.role}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-600">
                        {editingTimetableIndex === index ? (
                          isManagerLike ? (
                            <input
                              type="date"
                              value={editingTimetableEntry.startDate}
                              onChange={(e) => setEditingTimetableEntry({ ...editingTimetableEntry, startDate: e.target.value })}
                              className="w-full px-2 py-1 border border-gray-300 rounded"
                            />
                          ) : (
                            entry.startDate ? new Date(entry.startDate).toLocaleDateString() : "-"
                          )
                        ) : (entry.startDate ? new Date(entry.startDate).toLocaleDateString() : "-")}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-600">
                        {editingTimetableIndex === index ? (
                          isManagerLike ? (
                            <input
                              type="date"
                              value={editingTimetableEntry.endDate}
                              onChange={(e) => setEditingTimetableEntry({ ...editingTimetableEntry, endDate: e.target.value })}
                              className="w-full px-2 py-1 border border-gray-300 rounded"
                            />
                          ) : (
                            entry.endDate ? new Date(entry.endDate).toLocaleDateString() : "-"
                          )
                        ) : (entry.endDate ? new Date(entry.endDate).toLocaleDateString() : "-")}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-600">
                        {editingTimetableIndex === index ? (
                          <input
                            type="text"

                            inputMode="decimal"
                            value={editingTimetableEntry.estimatedHours}
                            onChange={(e) => setEditingTimetableEntry({ ...editingTimetableEntry, estimatedHours: e.target.value })}
                            className="w-24 px-2 py-1 border border-gray-300 rounded"
                          />
                        ) : (entry.estimatedHours || "-")}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-600">
                        {editingTimetableIndex === index ? (
                          <textarea
                            value={editingTimetableEntry.responsibilities}
                            onChange={(e) => setEditingTimetableEntry({ ...editingTimetableEntry, responsibilities: e.target.value })}
                            rows={2}
                            className="w-full px-2 py-1 border border-gray-300 rounded"
                          />
                        ) : entry.responsibilities}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-600">
                        {editingTimetableIndex === index ? (
                          <div className="flex items-center gap-2">
                            <button
                              onClick={handleSaveTimetableEdit}
                              className="text-green-600 hover:text-green-800 font-medium"
                            >
                              Save
                            </button>
                            <button
                              onClick={handleCancelTimetableEdit}
                              className="text-red-600 hover:text-red-800 font-medium"
                            >
                              Cancel
                            </button>
                          </div>
                        ) : (
                          canEditTimetableEntry(entry) ? (
                            <button
                              onClick={() => handleEditTimetableEntry(index, entry)}
                              className="text-blue-600 hover:text-blue-800 font-medium"
                            >
                              Edit
                            </button>
                          ) : (
                            <span className="text-xs text-gray-400">View only</span>
                          )
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {(!planning?.auditTimetable || planning.auditTimetable.length === 0) && (
                <div className="text-center py-8 text-gray-500">
                  No timetable entries yet. Add entries using the form above.
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Resources & References Tab */}
      {activeTab === "resources" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Available Resources</h3>
            <textarea
              value={resources}
              onChange={(e) => setResources(e.target.value)}
              className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
              rows={6}
              placeholder="Describe available resources, team capabilities, tools, and any constraints..."
            />
            <button
              onClick={handleSaveResources}
              className="mt-3 bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
            >
              Save Resources
            </button>
          </div>

          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Balance Sheet References</h3>
            
            {/* Manual Entry */}
            <div className="flex gap-2 mb-3">
              <input
                type="text"
                value={newBalanceSheetRef}
                onChange={(e) => setNewBalanceSheetRef(e.target.value)}
                className="flex-1 px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                placeholder="Add balance sheet reference..."
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    handleAddBalanceSheetRef();
                  }
                }}
              />
              <button
                onClick={handleAddBalanceSheetRef}
                className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
              >
                Add
              </button>
            </div>

            {/* Trial Balance Selector */}
            <div className="mb-4">
              <button
                onClick={() => setShowTrialBalanceSelector(!showTrialBalanceSelector)}
                className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors text-sm"
              >
                {showTrialBalanceSelector ? "Hide" : "Select from"} Trial Balance
              </button>
            </div>

            {/* Trial Balance Entries */}
            {showTrialBalanceSelector && (
              <div className="mb-4 bg-white rounded-lg border p-4 max-h-64 overflow-y-auto">
                <h4 className="font-medium text-gray-900 mb-3">Trial Balance Accounts</h4>
                {trialBalanceEntries && trialBalanceEntries.length > 0 ? (
                  <div className="space-y-2">
                    {trialBalanceEntries.map((entry) => (
                      <div
                        key={entry._id}
                        className="flex justify-between items-center p-2 border rounded hover:bg-gray-50 cursor-pointer"
                        onClick={() => handleAddTrialBalanceRef(entry.accountName)}
                      >
                        <div className="flex-1">
                          <div className="flex items-center gap-2">
                            <span className="font-medium text-sm">{entry.accountName}</span>
                            <span className="px-2 py-1 text-xs rounded bg-blue-100 text-blue-800">
                              {entry.lineItem || "No Line Item"}
                            </span>
                          </div>
                          <div className="text-xs text-gray-500 mt-1">
                            Debit: {formatCurrency(entry.debitAmount)} | Credit: {formatCurrency(entry.creditAmount)}
                          </div>
                        </div>
                        <button
                          className="text-blue-600 hover:text-blue-800 text-xs font-medium ml-2"
                          onClick={(e) => {
                            e.stopPropagation();
                            handleAddTrialBalanceRef(entry.accountName);
                          }}
                        >
                          Add
                        </button>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="text-center py-4 text-gray-500 text-sm">
                    No trial balance entries found. Please add entries in the Trial Balance step first.
                  </div>
                )}
              </div>
            )}

            {/* Current References */}
            <div className="space-y-2">
              {balanceSheetRefs.map((ref, index) => (
                <div key={index} className="flex justify-between items-center bg-white p-2 rounded border">
                  <span className="text-sm text-gray-900">{ref}</span>
                  <button
                    onClick={() => handleRemoveBalanceSheetRef(index)}
                    className="text-red-600 hover:text-red-800 text-sm"
                  >
                    Remove
                  </button>
                </div>
              ))}
              {balanceSheetRefs.length === 0 && (
                <div className="text-center py-4 text-gray-500 text-sm">
                  No balance sheet references added yet.
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Documents Tab */}
      {activeTab === "documents" && (
        <DocumentUpload projectId={project._id} step="planning" />
      )}

      {/* Navigation Buttons */}
      <div className="mt-8 flex justify-between">
        {onGoToPreviousStep && (
          <button
            onClick={onGoToPreviousStep}
            className="bg-gray-600 text-white px-6 py-3 rounded-lg hover:bg-gray-700 transition-colors"
          >
            ← Back to Trial Balance
          </button>
        )}
        <button
          onClick={handleProceedToBrainstorming}
          disabled={!planning || planning.identifiedRisks.length === 0}
          className="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700 transition-colors disabled:opacity-50 disabled:cursor-not-allowed ml-auto"
        >
          Proceed to Brainstorming →
        </button>
      </div>
    </div>
  );
}