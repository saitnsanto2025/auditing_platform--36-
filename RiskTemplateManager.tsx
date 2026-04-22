import { useState } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../convex/_generated/api";
import { toast } from "sonner";

const riskCategories = [
  { value: "financial", label: "Financial" },
  { value: "operational", label: "Operational" },
  { value: "compliance", label: "Compliance" },
  { value: "strategic", label: "Strategic" },
  { value: "reputational", label: "Reputational" },
];

const severityLevels = [
  { value: "low", label: "Low" },
  { value: "medium", label: "Medium" },
  { value: "high", label: "High" },
  { value: "critical", label: "Critical" },
];

const severityColors = {
  low: "bg-green-100 text-green-800",
  medium: "bg-yellow-100 text-yellow-800",
  high: "bg-orange-100 text-orange-800",
  critical: "bg-red-100 text-red-800",
};

export function RiskTemplateManager() {
  const [showCreateForm, setShowCreateForm] = useState(false);
  const [selectedCategory, setSelectedCategory] = useState<string>("");
  const [formData, setFormData] = useState({
    name: "",
    description: "",
    category: "financial" as const,
    severity: "medium" as const,
    auditProcedures: [""],
    requiredEvidence: [""],
    isPublic: false,
  });

  const riskTemplates = useQuery(api.riskTemplates.getRiskTemplates, {
    category: selectedCategory as any || undefined,
  });
  const createRiskTemplate = useMutation(api.riskTemplates.createRiskTemplate);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    
    if (!formData.name.trim() || !formData.description.trim()) {
      toast.error("Name and description are required");
      return;
    }

    const procedures = formData.auditProcedures.filter(p => p.trim());
    const evidence = formData.requiredEvidence.filter(e => e.trim());

    if (procedures.length === 0) {
      toast.error("At least one audit procedure is required");
      return;
    }

    try {
      await createRiskTemplate({
        name: formData.name,
        description: formData.description,
        category: formData.category,
        severity: formData.severity,
        likelihood: "medium",
        impact: "medium",
        auditProcedures: procedures,
        requiredEvidence: evidence,
        isPublic: formData.isPublic,
      });

      setFormData({
        name: "",
        description: "",
        category: "financial",
        severity: "medium",
        auditProcedures: [""],
        requiredEvidence: [""],
        isPublic: false,
      });
      setShowCreateForm(false);
      toast.success("Risk template created successfully");
    } catch (error) {
      toast.error("Failed to create risk template");
      console.error(error);
    }
  };

  const addProcedureField = () => {
    setFormData({
      ...formData,
      auditProcedures: [...formData.auditProcedures, ""],
    });
  };

  const updateProcedure = (index: number, value: string) => {
    const updated = [...formData.auditProcedures];
    updated[index] = value;
    setFormData({ ...formData, auditProcedures: updated });
  };

  const removeProcedure = (index: number) => {
    if (formData.auditProcedures.length > 1) {
      const updated = formData.auditProcedures.filter((_, i) => i !== index);
      setFormData({ ...formData, auditProcedures: updated });
    }
  };

  const addEvidenceField = () => {
    setFormData({
      ...formData,
      requiredEvidence: [...formData.requiredEvidence, ""],
    });
  };

  const updateEvidence = (index: number, value: string) => {
    const updated = [...formData.requiredEvidence];
    updated[index] = value;
    setFormData({ ...formData, requiredEvidence: updated });
  };

  const removeEvidence = (index: number) => {
    if (formData.requiredEvidence.length > 1) {
      const updated = formData.requiredEvidence.filter((_, i) => i !== index);
      setFormData({ ...formData, requiredEvidence: updated });
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-xl font-semibold text-gray-900">Risk Templates</h2>
          <p className="text-gray-600">Create and manage reusable risk assessment templates</p>
        </div>
        <button
          onClick={() => setShowCreateForm(!showCreateForm)}
          className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
        >
          Create Template
        </button>
      </div>

      {/* Filter */}
      <div className="flex gap-4 items-center">
        <label className="text-sm font-medium text-gray-700">Filter by category:</label>
        <select
          value={selectedCategory}
          onChange={(e) => setSelectedCategory(e.target.value)}
          className="px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
        >
          <option value="">All Categories</option>
          {riskCategories.map((category) => (
            <option key={category.value} value={category.value}>
              {category.label}
            </option>
          ))}
        </select>
      </div>

      {/* Create Form */}
      {showCreateForm && (
        <div className="bg-white border border-gray-200 rounded-lg p-6">
          <h3 className="text-lg font-semibold text-gray-900 mb-4">Create Risk Template</h3>
          
          <form onSubmit={handleSubmit} className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Template Name
                </label>
                <input
                  type="text"
                  value={formData.name}
                  onChange={(e) => setFormData({ ...formData, name: e.target.value })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="e.g., Revenue Recognition Risk"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Category
                </label>
                <select
                  value={formData.category}
                  onChange={(e) => setFormData({ ...formData, category: e.target.value as any })}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                >
                  {riskCategories.map((category) => (
                    <option key={category.value} value={category.value}>
                      {category.label}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">
                Description
              </label>
              <textarea
                value={formData.description}
                onChange={(e) => setFormData({ ...formData, description: e.target.value })}
                className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                rows={3}
                placeholder="Describe the risk and its potential impact..."
              />
            </div>

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">
                Severity Level
              </label>
              <select
                value={formData.severity}
                onChange={(e) => setFormData({ ...formData, severity: e.target.value as any })}
                className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
              >
                {severityLevels.map((level) => (
                  <option key={level.value} value={level.value}>
                    {level.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-2">
                Audit Procedures
              </label>
              {formData.auditProcedures.map((procedure, index) => (
                <div key={index} className="flex gap-2 mb-2">
                  <input
                    type="text"
                    value={procedure}
                    onChange={(e) => updateProcedure(index, e.target.value)}
                    className="flex-1 px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="Describe the audit procedure..."
                  />
                  {formData.auditProcedures.length > 1 && (
                    <button
                      type="button"
                      onClick={() => removeProcedure(index)}
                      className="text-red-600 hover:text-red-800 px-2"
                    >
                      Remove
                    </button>
                  )}
                </div>
              ))}
              <button
                type="button"
                onClick={addProcedureField}
                className="text-blue-600 hover:text-blue-800 text-sm"
              >
                + Add Procedure
              </button>
            </div>

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-2">
                Required Evidence
              </label>
              {formData.requiredEvidence.map((evidence, index) => (
                <div key={index} className="flex gap-2 mb-2">
                  <input
                    type="text"
                    value={evidence}
                    onChange={(e) => updateEvidence(index, e.target.value)}
                    className="flex-1 px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="Describe the required evidence..."
                  />
                  {formData.requiredEvidence.length > 1 && (
                    <button
                      type="button"
                      onClick={() => removeEvidence(index)}
                      className="text-red-600 hover:text-red-800 px-2"
                    >
                      Remove
                    </button>
                  )}
                </div>
              ))}
              <button
                type="button"
                onClick={addEvidenceField}
                className="text-blue-600 hover:text-blue-800 text-sm"
              >
                + Add Evidence
              </button>
            </div>

            <div className="flex items-center">
              <input
                type="checkbox"
                id="isPublic"
                checked={formData.isPublic}
                onChange={(e) => setFormData({ ...formData, isPublic: e.target.checked })}
                className="mr-2"
              />
              <label htmlFor="isPublic" className="text-sm text-gray-700">
                Make this template public (visible to all users)
              </label>
            </div>

            <div className="flex gap-3">
              <button
                type="submit"
                className="bg-blue-600 text-white px-6 py-2 rounded-md hover:bg-blue-700 transition-colors"
              >
                Create Template
              </button>
              <button
                type="button"
                onClick={() => setShowCreateForm(false)}
                className="bg-gray-300 text-gray-700 px-6 py-2 rounded-md hover:bg-gray-400 transition-colors"
              >
                Cancel
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Templates List */}
      <div className="grid gap-4 md:grid-cols-2 lg:grid-cols-3">
        {riskTemplates?.map((template) => (
          <div key={template._id} className="bg-white border border-gray-200 rounded-lg p-4">
            <div className="flex justify-between items-start mb-3">
              <h3 className="font-semibold text-gray-900">{template.name}</h3>
              <span className={`px-2 py-1 text-xs font-medium rounded-full ${severityColors[template.severity]}`}>
                {severityLevels.find(s => s.value === template.severity)?.label}
              </span>
            </div>
            
            <p className="text-sm text-gray-600 mb-3">{template.description}</p>
            
            <div className="space-y-2 text-sm">
              <div>
                <span className="font-medium text-gray-700">Category:</span>{" "}
                {riskCategories.find(c => c.value === template.category)?.label}
              </div>
              
              <div>
                <span className="font-medium text-gray-700">Procedures:</span>{" "}
                {template.auditProcedures?.length || 0}
              </div>
              
              <div>
                <span className="font-medium text-gray-700">Evidence:</span>{" "}
                {template.requiredEvidence?.length || 0} items
              </div>
              
              {template.isPublic && (
                <div className="text-xs text-blue-600">Public Template</div>
              )}
            </div>
          </div>
        ))}
      </div>

      {(!riskTemplates || riskTemplates.length === 0) && (
        <div className="text-center py-12 text-gray-500">
          No risk templates found. Create your first template to get started.
        </div>
      )}
    </div>
  );
}
