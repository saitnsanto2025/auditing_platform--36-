import { useState, useEffect, useRef } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../../convex/_generated/api";
import { Id } from "../../../convex/_generated/dataModel";
import { toast } from "sonner";
import { renderAsync } from "docx-preview";
import * as XLSX from "xlsx";

// ─── Word Preview ─────────────────────────────────────────────────────────────
function WordPreview({ arrayBuffer }: { arrayBuffer: ArrayBuffer }) {
  const containerRef = useRef<HTMLDivElement>(null);
  const [error, setError] = useState(false);

  useEffect(() => {
    if (!containerRef.current) return;
    containerRef.current.innerHTML = "";
    setError(false);
    renderAsync(arrayBuffer, containerRef.current, undefined, {
      className: "docx-inner",
      ignoreWidth: true,
      ignoreHeight: true,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
    } as any).catch(() => setError(true));
  }, [arrayBuffer]);

  if (error) {
    return (
      <div className="flex flex-col items-center justify-center h-full gap-3 text-gray-500">
        <span className="text-3xl">⚠️</span>
        <p className="text-sm">Could not render this Word document.</p>
      </div>
    );
  }

  return (
    <div className="w-full h-full overflow-auto bg-gray-200 p-4">
      <style>{`
        .docx-inner { background: white; padding: 40px 48px; max-width: 860px;
          margin: 0 auto; box-shadow: 0 2px 12px rgba(0,0,0,0.12); border-radius: 4px; }
        .docx-inner p { margin: 0 0 4px; }
        .docx-inner table { border-collapse: collapse; width: 100%; }
        .docx-inner td, .docx-inner th { border: 1px solid #ccc; padding: 4px 8px; }
      `}</style>
      <div ref={containerRef} />
    </div>
  );
}

// ─── Excel Preview ────────────────────────────────────────────────────────────
function ExcelPreview({ arrayBuffer }: { arrayBuffer: ArrayBuffer }) {
  const workbook = XLSX.read(arrayBuffer, { type: "array" });
  const [activeSheet, setActiveSheet] = useState(workbook.SheetNames[0]);

  const sheet = workbook.Sheets[activeSheet];
  const html = XLSX.utils.sheet_to_html(sheet, { id: "xlsx-tbl", editable: false });

  return (
    <div className="flex flex-col h-full">
      {workbook.SheetNames.length > 1 && (
        <div className="flex gap-1 px-3 pt-2 bg-gray-100 border-b border-gray-200 overflow-x-auto flex-shrink-0">
          {workbook.SheetNames.map((name) => (
            <button
              key={name}
              onClick={() => setActiveSheet(name)}
              className={`px-3 py-1.5 text-xs rounded-t font-medium whitespace-nowrap transition-colors ${
                activeSheet === name
                  ? "bg-white border border-b-white border-gray-300 text-blue-700 -mb-px"
                  : "text-gray-600 hover:bg-gray-200"
              }`}
            >
              {name}
            </button>
          ))}
        </div>
      )}
      <div className="flex-1 overflow-auto bg-white p-2">
        <style>{`
          #xlsx-tbl { border-collapse: collapse; font-size: 12px;
            font-family: Calibri, Arial, sans-serif; }
          #xlsx-tbl td, #xlsx-tbl th {
            border: 1px solid #d0d0d0; padding: 3px 8px;
            white-space: nowrap; min-width: 60px; }
          #xlsx-tbl tr:first-child td, #xlsx-tbl tr:first-child th {
            background: #f0f0f0; font-weight: 600; }
        `}</style>
        <div dangerouslySetInnerHTML={{ __html: html }} />
      </div>
    </div>
  );
}

// ─── Text Preview ─────────────────────────────────────────────────────────────
function TextPreview({ objectUrl }: { objectUrl: string }) {
  const [text, setText] = useState<string>("");
  useEffect(() => {
    fetch(objectUrl).then((r) => r.text()).then(setText);
  }, [objectUrl]);
  return (
    <pre className="w-full h-full overflow-auto p-6 text-sm text-gray-800 whitespace-pre-wrap font-mono bg-white">
      {text}
    </pre>
  );
}

// ─── Document Preview Modal ───────────────────────────────────────────────────
function DocumentPreviewModal({
  url,
  docNumber,
  onClose,
}: {
  url: string;
  docNumber: number;
  onClose: () => void;
}) {
  const [arrayBuffer, setArrayBuffer] = useState<ArrayBuffer | null>(null);
  const [objectUrl, setObjectUrl] = useState<string | null>(null);
  const [contentType, setContentType] = useState<string | null>(null);
  const [loadState, setLoadState] = useState<"loading" | "ready" | "error">("loading");

  useEffect(() => {
    let cancelled = false;
    setLoadState("loading");
    setArrayBuffer(null);
    setObjectUrl(null);
    setContentType(null);

    fetch(url)
      .then(async (res) => {
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const ct = res.headers.get("content-type") || "";
        const buf = await res.arrayBuffer();
        if (cancelled) return;
        const blob = new Blob([buf], { type: ct });
        setContentType(ct);
        setArrayBuffer(buf);
        setObjectUrl(URL.createObjectURL(blob));
        setLoadState("ready");
      })
      .catch(() => {
        if (!cancelled) setLoadState("error");
      });

    return () => {
      cancelled = true;
      setObjectUrl((prev) => {
        if (prev) URL.revokeObjectURL(prev);
        return null;
      });
    };
  }, [url]);

  const isImage = contentType?.startsWith("image/") ?? false;
  const isPdf = contentType?.includes("pdf") ?? false;
  const isText = contentType?.startsWith("text/") ?? false;
  const isWord = !!(
    contentType?.includes("wordprocessingml") ||
    contentType?.includes("msword") ||
    contentType?.includes(".doc")
  );
  const isExcel = !!(
    contentType?.includes("spreadsheetml") ||
    contentType?.includes("ms-excel") ||
    contentType?.includes(".xls")
  );

  const fileIcon = isImage ? "🖼️" : isPdf ? "📑" : isWord ? "📝" : isExcel ? "📊" : "📄";

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/60 backdrop-blur-sm"
      onClick={onClose}
    >
      <div
        className="relative bg-white rounded-xl shadow-2xl flex flex-col"
        style={{ width: "min(92vw, 960px)", height: "min(90vh, 780px)" }}
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-3 border-b border-gray-200 rounded-t-xl bg-gray-50 flex-shrink-0">
          <div className="flex items-center gap-2">
            <span className="text-gray-500 text-lg">{fileIcon}</span>
            <span className="font-semibold text-gray-800 text-sm">
              Supporting Document {docNumber}
            </span>
            {contentType && (
              <span className="text-xs text-gray-400 font-mono bg-gray-100 px-2 py-0.5 rounded">
                {contentType.split(";")[0]}
              </span>
            )}
          </div>
          <div className="flex items-center gap-2">
            <a
              href={url}
              target="_blank"
              rel="noopener noreferrer"
              className="text-xs px-3 py-1.5 bg-blue-50 text-blue-700 hover:bg-blue-100 rounded-md font-medium transition-colors"
            >
              ↗ Open in new tab
            </a>
            <button
              onClick={onClose}
              className="text-gray-400 hover:text-gray-700 transition-colors w-7 h-7 flex items-center justify-center rounded-md hover:bg-gray-200 text-xl leading-none"
              aria-label="Close preview"
            >
              ×
            </button>
          </div>
        </div>

        {/* Preview Body */}
        <div className="flex-1 overflow-hidden rounded-b-xl bg-gray-100 relative">
          {loadState === "loading" && (
            <div className="absolute inset-0 flex flex-col items-center justify-center gap-3 text-gray-500">
              <svg className="animate-spin w-8 h-8 text-blue-500" fill="none" viewBox="0 0 24 24">
                <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
                <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8v8H4z" />
              </svg>
              <span className="text-sm">Loading document…</span>
            </div>
          )}

          {loadState === "error" && (
            <div className="absolute inset-0 flex flex-col items-center justify-center gap-4 text-gray-500 p-8">
              <span className="text-4xl">⚠️</span>
              <p className="text-sm text-center">Could not load this document for preview.</p>
              <a
                href={url}
                target="_blank"
                rel="noopener noreferrer"
                className="text-sm px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors"
              >
                ↗ Open in new tab instead
              </a>
            </div>
          )}

          {loadState === "ready" && (
            <>
              {isImage && objectUrl && (
                <div className="w-full h-full flex items-center justify-center p-6 overflow-auto">
                  <img
                    src={objectUrl}
                    alt={`Document ${docNumber}`}
                    className="max-w-full max-h-full object-contain rounded shadow-lg"
                  />
                </div>
              )}
              {isPdf && objectUrl && (
                <object
                  data={objectUrl}
                  type="application/pdf"
                  className="w-full h-full border-0"
                >
                  <div className="absolute inset-0 flex flex-col items-center justify-center gap-4 text-gray-500 p-8">
                    <span className="text-4xl">📑</span>
                    <p className="text-sm text-center">Your browser can't display this PDF inline.</p>
                    <a href={url} target="_blank" rel="noopener noreferrer"
                      className="text-sm px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors">
                      ↗ Open in new tab
                    </a>
                  </div>
                </object>
              )}
              {isWord && arrayBuffer && <WordPreview arrayBuffer={arrayBuffer} />}
              {isExcel && arrayBuffer && <ExcelPreview arrayBuffer={arrayBuffer} />}
              {isText && objectUrl && <TextPreview objectUrl={objectUrl} />}
              {!isImage && !isPdf && !isWord && !isExcel && !isText && (
                <div className="absolute inset-0 flex flex-col items-center justify-center gap-4 text-gray-500 p-8">
                  <span className="text-4xl">📄</span>
                  <p className="text-sm text-center">Preview not available for this file type.</p>
                  <a href={url} target="_blank" rel="noopener noreferrer"
                    className="text-sm px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors">
                    ↗ Open in new tab
                  </a>
                </div>
              )}
            </>
          )}
        </div>
      </div>
    </div>
  );
}

// ─── Interfaces ───────────────────────────────────────────────────────────────
interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
}

interface RiskConfirmationStepProps {
  project: Project;
  onGoToPreviousStep?: () => void;
  onGoToNextStep?: () => void;
}

// ─── Main Component ───────────────────────────────────────────────────────────
export function RiskConfirmationStep({ project, onGoToPreviousStep, onGoToNextStep }: RiskConfirmationStepProps) {
  const [selectedRiskIndex, setSelectedRiskIndex] = useState<number | null>(null);
  const [formData, setFormData] = useState({
    confirmationStatus: "pending" as "pending" | "confirmed" | "not_confirmed" | "requires_review",
    evidenceDescription: "",
    auditProcedures: "",
    findings: "",
    conclusion: "",
  });
  const [uploadedFiles, setUploadedFiles] = useState<Id<"_storage">[]>([]);
  const [isUploading, setIsUploading] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [previewDoc, setPreviewDoc] = useState<{ url: string; index: number } | null>(null);

  const brainstormingSession = useQuery(api.brainstormingSessions.getSession, {
    auditProjectId: project._id,
  });
  const confirmations = useQuery(api.riskConfirmations.getConfirmations, {
    auditProjectId: project._id,
  });
  const collaborators = useQuery(api.auditProjects.listProjectCollaborators, {
    projectId: project._id,
  });

  const canViewSupportingDocuments = useQuery(api.rbac.hasPermission, {
    permission: "view_supporting_documents",
    projectId: project._id,
  });
  const canUploadSupportingDocuments = useQuery(api.rbac.hasPermission, {
    permission: "upload_supporting_documents",
    projectId: project._id,
  });
  const canRemoveSupportingDocuments = useQuery(api.rbac.hasPermission, {
    permission: "remove_supporting_documents",
    projectId: project._id,
  });

  // canSignOff kept for future use
  useQuery(api.rbac.hasPermission, {
    permission: "approve_risk_confirmation",
    projectId: project._id,
  });
  const signOffRiskConfirmation = useMutation(api.rbac.signOffRiskConfirmation);
  void signOffRiskConfirmation;

  const generateUploadUrl = useMutation(api.documents.generateUploadUrl);
  const createOrUpdateConfirmation = useMutation(api.riskConfirmations.createOrUpdateConfirmation);

  const supportingDocumentUrls = useQuery(api.documents.getStorageUrls, {
    storageIds: (canViewSupportingDocuments || canUploadSupportingDocuments) ? uploadedFiles : [],
  });

  const selectedRisks = brainstormingSession?.selectedRisks?.filter((r: any) => r.selected) || [];
  const currentRisk = selectedRiskIndex !== null ? selectedRisks[selectedRiskIndex] : null;

  const existingConfirmation = currentRisk
    ? confirmations?.find((c) => c.riskDescription === currentRisk.description)
    : null;

  useEffect(() => {
    if (existingConfirmation) {
      setFormData({
        confirmationStatus: existingConfirmation.confirmationStatus,
        evidenceDescription: existingConfirmation.evidenceDescription,
        auditProcedures: existingConfirmation.auditProcedures,
        findings: existingConfirmation.findings,
        conclusion: existingConfirmation.conclusion,
      });
      setUploadedFiles(existingConfirmation.supportingDocuments || []);
    } else {
      setFormData({
        confirmationStatus: "pending",
        evidenceDescription: "",
        auditProcedures: currentRisk?.auditApproach || "",
        findings: "",
        conclusion: "",
      });
      setUploadedFiles([]);
    }
  }, [selectedRiskIndex, existingConfirmation, currentRisk]);

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const files = event.target.files;
    if (!files || files.length === 0) return;
    setIsUploading(true);
    try {
      const newFileIds: Id<"_storage">[] = [];
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const uploadUrl = await generateUploadUrl();
        const result = await fetch(uploadUrl, {
          method: "POST",
          headers: { "Content-Type": file.type },
          body: file,
        });
        if (!result.ok) throw new Error(`Failed to upload ${file.name}`);
        const { storageId } = await result.json();
        newFileIds.push(storageId);
      }
      setUploadedFiles([...uploadedFiles, ...newFileIds]);
      toast.success(`${files.length} file(s) uploaded successfully`);
    } catch (error) {
      toast.error("Failed to upload files");
      console.error(error);
    } finally {
      setIsUploading(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handleRemoveFile = (index: number) => {
    setUploadedFiles(uploadedFiles.filter((_, i) => i !== index));
  };

  const getSupportingDocumentUrl = (fileId: Id<"_storage">) => {
    const match = supportingDocumentUrls?.find((doc) => doc.storageId === fileId);
    return match?.url || null;
  };

  const handleSaveConfirmation = async () => {
    if (!currentRisk) { toast.error("Please select a risk first"); return; }
    if (!formData.evidenceDescription || !formData.auditProcedures) {
      toast.error("Please fill in evidence description and audit procedures");
      return;
    }
    try {
      const assignedToId = (currentRisk as any).assignedToUserId;
      await createOrUpdateConfirmation({
        auditProjectId: project._id,
        riskDescription: currentRisk.description,
        confirmationStatus: formData.confirmationStatus,
        evidenceDescription: formData.evidenceDescription,
        auditProcedures: formData.auditProcedures,
        findings: formData.findings,
        conclusion: formData.conclusion,
        assignedTo: assignedToId,
        supportingDocuments: uploadedFiles,
      });
      toast.success("Risk confirmation saved successfully");
    } catch (error: any) {
      toast.error(error.message || "Failed to save risk confirmation");
      console.error("Save error:", error);
    }
  };

  const handleProceedToReporting = () => {
    const unconfirmedRisks = selectedRisks.filter((risk: any) => {
      const confirmation = confirmations?.find((c: any) => c.riskDescription === risk.description);
      return !confirmation || confirmation.confirmationStatus === "pending";
    });
    if (unconfirmedRisks.length > 0) {
      toast.error(`Please confirm all risks before proceeding. ${unconfirmedRisks.length} risk(s) still pending.`);
      return;
    }
    onGoToNextStep?.();
  };

  const getAssignedUserName = (risk: any) => {
    if (risk.assignedToName?.trim()) return risk.assignedToName;
    if (risk.assignedToUserId) {
      const c = collaborators?.find((c: any) => c._id === risk.assignedToUserId);
      if (c) return c.name || c.email || "Unknown User";
    }
    if (risk.assignedTo) {
      if (risk.assignedTo.length > 20 && !risk.assignedTo.includes(" ")) {
        const c = collaborators?.find((c: any) => c._id === risk.assignedTo);
        return c ? (c.name || c.email || "Unknown User") : "Unknown User";
      }
      return risk.assignedTo;
    }
    return "Unassigned";
  };

  const getConfirmationStatus = (riskDescription: string) => {
    const confirmation = confirmations?.find((c) => c.riskDescription === riskDescription);
    if (!confirmation) return { status: "Not Started", color: "bg-gray-100 text-gray-800" };
    switch (confirmation.confirmationStatus) {
      case "confirmed": return { status: "Confirmed", color: "bg-green-100 text-green-800" };
      case "not_confirmed": return { status: "Not Confirmed", color: "bg-red-100 text-red-800" };
      case "requires_review": return { status: "Requires Review", color: "bg-yellow-100 text-yellow-800" };
      default: return { status: "Pending", color: "bg-blue-100 text-blue-800" };
    }
  };

  if (!brainstormingSession) {
    return (
      <div className="p-6">
        <div className="text-center py-12 text-gray-500">Loading brainstorming session data...</div>
      </div>
    );
  }

  if (selectedRisks.length === 0) {
    return (
      <div className="p-6">
        <div className="mb-6">
          <h2 className="text-xl font-semibold text-gray-900 mb-2">Step 4: Risk Confirmation</h2>
          <p className="text-gray-600">No risks were selected in the brainstorming session.</p>
        </div>
        {onGoToPreviousStep && (
          <button onClick={onGoToPreviousStep} className="bg-gray-600 text-white px-6 py-3 rounded-lg hover:bg-gray-700 transition-colors">
            ← Back to Brainstorming
          </button>
        )}
      </div>
    );
  }

  const canSeeDocuments = canViewSupportingDocuments || canUploadSupportingDocuments;

  return (
    <div className="p-6">
      {previewDoc && (
        <DocumentPreviewModal
          url={previewDoc.url}
          docNumber={previewDoc.index}
          onClose={() => setPreviewDoc(null)}
        />
      )}

      <div className="mb-6">
        <h2 className="text-xl font-semibold text-gray-900 mb-2">Step 4: Risk Confirmation</h2>
        <p className="text-gray-600">Confirm identified risks with supporting documents and evidence.</p>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        {/* Left Panel - Risk List */}
        <div className="lg:col-span-1">
          <h3 className="font-medium text-gray-900 mb-4">Selected Risks ({selectedRisks.length})</h3>
          <div className="space-y-2">
            {selectedRisks.map((risk: any, index: number) => {
              const status = getConfirmationStatus(risk.description);
              const isSelected = selectedRiskIndex === index;
              return (
                <button
                  key={index}
                  onClick={() => setSelectedRiskIndex(index)}
                  className={`w-full text-left p-4 rounded-lg border transition-all ${
                    isSelected ? "border-blue-500 bg-blue-50" : "border-gray-200 bg-white hover:border-gray-300"
                  }`}
                >
                  <div className="flex justify-between items-start mb-2">
                    <span className="font-medium text-sm line-clamp-2">{risk.description}</span>
                    <span className={`px-2 py-1 text-xs rounded whitespace-nowrap ml-2 ${status.color}`}>
                      {status.status}
                    </span>
                  </div>
                  <div className="text-xs text-gray-600 space-y-1">
                    <div>Priority: <span className="font-medium capitalize">{risk.priority}</span></div>
                    <div>Assigned: <span className="font-medium">{getAssignedUserName(risk)}</span></div>
                    <div>Hours: <span className="font-medium">{risk.estimatedHours}h</span></div>
                  </div>
                </button>
              );
            })}
          </div>
        </div>

        {/* Right Panel - Confirmation Form */}
        <div className="lg:col-span-2">
          {currentRisk ? (
            <div className="bg-white border border-gray-200 rounded-lg p-6">
              <h3 className="font-semibold text-lg text-gray-900 mb-4">{currentRisk.description}</h3>

              {/* Risk Details */}
              <div className="bg-gray-50 rounded-lg p-4 mb-6">
                <h4 className="font-medium text-gray-900 mb-3">Risk Information</h4>
                <div className="grid grid-cols-2 gap-4 text-sm">
                  <div>
                    <span className="text-gray-600">Priority:</span>
                    <span className="ml-2 font-medium capitalize">{(currentRisk as any).priority}</span>
                  </div>
                  <div>
                    <span className="text-gray-600">Estimated Hours:</span>
                    <span className="ml-2 font-medium">{currentRisk.estimatedHours}h</span>
                  </div>
                  <div className="col-span-2">
                    <span className="text-gray-600">Assigned To:</span>
                    <span className="ml-2 font-medium">{getAssignedUserName(currentRisk)}</span>
                  </div>
                  {currentRisk.auditApproach && (
                    <div className="col-span-2">
                      <span className="text-gray-600">Audit Approach:</span>
                      <span className="ml-2 font-medium capitalize">{currentRisk.auditApproach}</span>
                    </div>
                  )}
                </div>
              </div>

              {/* Confirmation Status */}
              <div className="mb-4">
                <label className="block text-sm font-medium text-gray-700 mb-2">Confirmation Status</label>
                <select
                  value={formData.confirmationStatus}
                  onChange={(e) => setFormData({ ...formData, confirmationStatus: e.target.value as any })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                >
                  <option value="pending">Pending</option>
                  <option value="confirmed">Confirmed</option>
                  <option value="not_confirmed">Not Confirmed</option>
                  <option value="requires_review">Requires Review</option>
                </select>
              </div>

              {/* Evidence Description */}
              <div className="mb-4">
                <label className="block text-sm font-medium text-gray-700 mb-2">Evidence Description *</label>
                <textarea
                  value={formData.evidenceDescription}
                  onChange={(e) => setFormData({ ...formData, evidenceDescription: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  rows={3}
                  placeholder="Describe the evidence obtained..."
                />
              </div>

              {/* Audit Procedures */}
              <div className="mb-4">
                <label className="block text-sm font-medium text-gray-700 mb-2">Audit Procedures Performed *</label>
                <textarea
                  value={formData.auditProcedures}
                  onChange={(e) => setFormData({ ...formData, auditProcedures: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  rows={3}
                  placeholder="Detail the audit procedures performed..."
                />
              </div>

              {/* Findings */}
              <div className="mb-4">
                <label className="block text-sm font-medium text-gray-700 mb-2">Findings</label>
                <textarea
                  value={formData.findings}
                  onChange={(e) => setFormData({ ...formData, findings: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  rows={3}
                  placeholder="Document your findings..."
                />
              </div>

              {/* Conclusion */}
              <div className="mb-4">
                <label className="block text-sm font-medium text-gray-700 mb-2">Conclusion</label>
                <textarea
                  value={formData.conclusion}
                  onChange={(e) => setFormData({ ...formData, conclusion: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  rows={2}
                  placeholder="Your conclusion on this risk..."
                />
              </div>

              {/* Supporting Documents */}
              {canSeeDocuments && (
                <div className="mb-6">
                  <label className="block text-sm font-medium text-gray-700 mb-2">
                    Supporting Documents
                  </label>

                  {canUploadSupportingDocuments && (
                    <>
                      <input
                        ref={fileInputRef}
                        type="file"
                        multiple
                        accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg,.gif,.txt,.csv"
                        onChange={handleFileUpload}
                        className="hidden"
                      />
                      <button
                        onClick={() => fileInputRef.current?.click()}
                        disabled={isUploading}
                        className="mb-3 px-4 py-2 border border-gray-300 rounded-md hover:bg-gray-50 transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        {isUploading ? "Uploading..." : "📎 Upload Documents"}
                      </button>
                    </>
                  )}

                  {uploadedFiles.length === 0 ? (
                    <p className="text-sm text-gray-400 italic">No supporting documents uploaded yet.</p>
                  ) : (
                    <div className="space-y-2">
                      {uploadedFiles.map((fileId, index) => {
                        const docUrl = getSupportingDocumentUrl(fileId);
                        return (
                          <div
                            key={index}
                            className="flex items-center justify-between bg-gray-50 border border-gray-200 p-2.5 rounded-lg"
                          >
                            <div className="flex items-center gap-2">
                              <span className="text-gray-400">📄</span>
                              <span className="text-sm text-gray-700 font-medium">Document {index + 1}</span>
                            </div>
                            <div className="flex items-center gap-2">
                              {docUrl ? (
                                <button
                                  onClick={() => setPreviewDoc({ url: docUrl, index: index + 1 })}
                                  className="flex items-center gap-1 text-blue-600 hover:text-blue-800 hover:bg-blue-50 text-sm font-medium px-2.5 py-1 rounded-md transition-colors border border-blue-200 hover:border-blue-300"
                                >
                                  <span>🔍</span>
                                  <span>Preview</span>
                                </button>
                              ) : (
                                <span className="text-xs text-gray-400 italic">Generating link…</span>
                              )}
                              {canRemoveSupportingDocuments && (
                                <button
                                  onClick={() => handleRemoveFile(index)}
                                  className="text-red-500 hover:text-red-700 hover:bg-red-50 text-sm px-2.5 py-1 rounded-md transition-colors border border-red-200 hover:border-red-300"
                                >
                                  Remove
                                </button>
                              )}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}

              {/* Save Button */}
              <button
                onClick={handleSaveConfirmation}
                className="w-full bg-blue-600 text-white px-6 py-3 rounded-lg hover:bg-blue-700 transition-colors"
              >
                Save Confirmation
              </button>
            </div>
          ) : (
            <div className="bg-gray-50 border border-gray-200 rounded-lg p-12 text-center text-gray-500">
              Select a risk from the list to begin confirmation
            </div>
          )}
        </div>
      </div>

      {/* Navigation Buttons */}
      <div className="mt-8 flex justify-between">
        {onGoToPreviousStep && (
          <button
            onClick={onGoToPreviousStep}
            className="bg-gray-600 text-white px-6 py-3 rounded-lg hover:bg-gray-700 transition-colors"
          >
            ← Back to Brainstorming
          </button>
        )}
        <div className="ml-auto">
          <button
            onClick={handleProceedToReporting}
            className="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700 transition-colors"
          >
            Proceed to Reporting →
          </button>
        </div>
      </div>
    </div>
  );
}