import { useState, useRef } from "react";
import { useMutation, useQuery } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { toast } from "sonner";

interface DocumentUploadProps {
  projectId: Id<"auditProjects">;
  step: "trial_balance" | "planning" | "brainstorming" | "risk_confirmation" | "reporting" | "general";
  relatedRisk?: string;
  onUploadComplete?: () => void;
}

const fileTypeMap = {
  "application/pdf": "pdf",
  "image/jpeg": "image",
  "image/jpg": "image",
  "image/png": "image",
  "image/gif": "image",
  "application/vnd.ms-excel": "excel",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
  "application/msword": "word",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "word",
};

const allowedTypes = [
  "application/pdf",
  "image/jpeg",
  "image/jpg", 
  "image/png",
  "image/gif",
  "application/vnd.ms-excel",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  "application/msword",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
];

export function DocumentUpload({ projectId, step, relatedRisk, onUploadComplete }: DocumentUploadProps) {
  const [uploading, setUploading] = useState(false);
  const [dragOver, setDragOver] = useState(false);
  const [deletingDocId, setDeletingDocId] = useState<Id<"auditDocuments"> | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const generateUploadUrl = useMutation(api.documents.generateUploadUrl);
  const saveDocument = useMutation(api.documents.saveDocument);
  const deleteDocument = useMutation(api.documents.deleteDocument);
  const documents = useQuery(api.documents.getDocuments, { auditProjectId: projectId, step });

  const handleFileUpload = async (files: FileList) => {
    if (files.length === 0) return;

    setUploading(true);
    
    try {
      for (const file of Array.from(files)) {
        // Validate file type
        if (!allowedTypes.includes(file.type)) {
          toast.error(`File type ${file.type} is not supported. Please upload PDF, images, Excel, or Word documents.`);
          continue;
        }

        // Validate file size (10MB limit)
        if (file.size > 10 * 1024 * 1024) {
          toast.error(`File ${file.name} is too large. Maximum size is 10MB.`);
          continue;
        }

        // Generate upload URL
        const uploadUrl = await generateUploadUrl();

        // Upload file
        const result = await fetch(uploadUrl, {
          method: "POST",
          headers: { "Content-Type": file.type },
          body: file,
        });

        if (!result.ok) {
          throw new Error(`Upload failed for ${file.name}`);
        }

        const { storageId } = await result.json();

        // Get file extension
        const fileExtension = file.name.split('.').pop()?.toLowerCase() || '';
        
        // Determine document type
        const documentType = fileTypeMap[file.type as keyof typeof fileTypeMap] || "other";

        // Save document metadata
        await saveDocument({
          auditProjectId: projectId,
          step,
          documentName: file.name,
          documentType: documentType as any,
          fileExtension,
          fileSize: file.size,
          storageId,
          relatedRisk,
        });

        toast.success(`${file.name} uploaded successfully`);
      }
      
      // Call onUploadComplete callback if provided
      if (onUploadComplete) {
        onUploadComplete();
      }
    } catch (error) {
      console.error("Upload error:", error);
      toast.error("Failed to upload files");
    } finally {
      setUploading(false);
    }
  };

  const handleDeleteDocument = async (documentId: Id<"auditDocuments">, documentName: string) => {
    if (!confirm(`Are you sure you want to delete "${documentName}"? This action cannot be undone.`)) {
      return;
    }

    setDeletingDocId(documentId);
    
    try {
      await deleteDocument({ documentId });
      toast.success(`${documentName} deleted successfully`);
    } catch (error) {
      console.error("Delete error:", error);
      toast.error("Failed to delete document");
    } finally {
      setDeletingDocId(null);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragOver(false);
    
    const files = e.dataTransfer.files;
    handleFileUpload(files);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setDragOver(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    setDragOver(false);
  };

  const formatFileSize = (bytes: number) => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  };

  const getFileIcon = (documentType: string) => {
    switch (documentType) {
      case 'pdf': return '📄';
      case 'image': return '🖼️';
      case 'excel':
      case 'xlsx': return '📊';
      case 'word': return '📝';
      default: return '📎';
    }
  };

  return (
    <div className="space-y-6">
      {/* Upload Area */}
      <div
        className={`border-2 border-dashed rounded-lg p-8 text-center transition-colors ${
          dragOver 
            ? 'border-blue-400 bg-blue-50' 
            : 'border-gray-300 hover:border-gray-400'
        }`}
        onDrop={handleDrop}
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
      >
        <input
          ref={fileInputRef}
          type="file"
          multiple
          accept=".pdf,.jpg,.jpeg,.png,.gif,.xls,.xlsx,.doc,.docx"
          onChange={(e) => e.target.files && handleFileUpload(e.target.files)}
          className="hidden"
        />
        
        <div className="space-y-4">
          <div className="text-4xl">📁</div>
          <div>
            <p className="text-lg font-medium text-gray-900">
              Drop files here or click to upload
            </p>
            <p className="text-sm text-gray-600 mt-1">
              Supports PDF, Images (JPG, PNG, GIF), Excel (XLS, XLSX), Word (DOC, DOCX)
            </p>
            <p className="text-xs text-gray-500 mt-1">
              Maximum file size: 10MB per file
            </p>
          </div>
          
          <button
            onClick={() => fileInputRef.current?.click()}
            disabled={uploading}
            className="bg-blue-600 text-white px-6 py-2 rounded-md hover:bg-blue-700 transition-colors disabled:opacity-50"
          >
            {uploading ? "Uploading..." : "Choose Files"}
          </button>
        </div>
      </div>

      {/* Document List */}
      <div>
        <h4 className="font-medium text-gray-900 mb-4">
          Uploaded Documents ({documents?.length || 0})
        </h4>
        
        {documents && documents.length > 0 ? (
          <div className="space-y-3">
            {documents.map((doc) => (
              <div key={doc._id} className="flex items-center justify-between p-4 bg-gray-50 rounded-lg">
                <div className="flex items-center gap-3">
                  <span className="text-2xl">{getFileIcon(doc.documentType || "other")}</span>
                  <div>
                    <div className="font-medium text-gray-900">{doc.documentName}</div>
                    <div className="text-sm text-gray-600">
                      {formatFileSize(doc.fileSize)} • Uploaded by {doc.uploadedByUser?.name || "Unknown"} • {new Date(doc.uploadedAt).toLocaleDateString()}
                    </div>
                    {doc.tags && doc.tags.length > 0 && (
                      <div className="flex gap-1 mt-1">
                        {doc.tags.map((tag, index) => (
                          <span key={index} className="px-2 py-1 bg-blue-100 text-blue-800 text-xs rounded">
                            {tag}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
                
                <div className="flex items-center gap-2">
                  {doc.url && (
                    <a
                      href={doc.url}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="text-blue-600 hover:text-blue-800 text-sm font-medium"
                    >
                      View
                    </a>
                  )}
                  <button
                    onClick={() => handleDeleteDocument(doc._id, doc.documentName)}
                    disabled={deletingDocId === doc._id}
                    className="text-red-600 hover:text-red-800 text-sm disabled:opacity-50"
                  >
                    {deletingDocId === doc._id ? "Deleting..." : "Delete"}
                  </button>
                </div>
              </div>
            ))}
          </div>
        ) : (
          <div className="text-center py-8 text-gray-500">
            No documents uploaded yet for this step.
          </div>
        )}
      </div>
    </div>
  );
}
