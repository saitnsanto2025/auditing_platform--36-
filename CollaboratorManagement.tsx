import { useState } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { toast } from "sonner";

interface CollaboratorManagementProps {
  projectId: Id<"auditProjects">;
}

const roleColors: Record<string, string> = {
  partner: "bg-purple-100 text-purple-800",
  admin: "bg-red-100 text-red-800",
  senior_auditor: "bg-blue-100 text-blue-800",
  manager: "bg-indigo-100 text-indigo-800",
  auditor: "bg-green-100 text-green-800",
};

const roleLabels: Record<string, string> = {
  partner: "Partner",
  admin: "Admin",
  senior_auditor: "Senior Auditor / Reviewer",
  manager: "Manager",
  auditor: "Auditor",
};

const ROLE_DESCRIPTIONS: Record<string, string> = {
  partner: "Full access; can transfer partnership. Max 3 per project.",
  admin: "Can create orgs & projects; full org-level access; can manage team members",
  senior_auditor: "Can edit projects; view confidential docs; approve reports and risks; no team member management",
  manager: "Can create projects; change member roles; approve reports and risks; view confidential docs",
  auditor: "Can upload docs (not delete); view-only in planning; can fill risk confirmation (no supporting docs)",
};

export function CollaboratorManagement({ projectId }: CollaboratorManagementProps) {
  const [showAddForm, setShowAddForm] = useState(false);
  const [showTransferForm, setShowTransferForm] = useState(false);
  const [transferFrom, setTransferFrom] = useState<Id<"users"> | "">("");
  const [transferTo, setTransferTo] = useState<Id<"users"> | "">("");
  const [selectedUserId, setSelectedUserId] = useState<Id<"users"> | "">("");
  const [newCollaboratorRole, setNewCollaboratorRole] = useState<
    "partner" | "admin" | "senior_auditor" | "manager" | "auditor"
  >("auditor");

  const collaborators = useQuery(api.auditProjects.listProjectCollaborators, { projectId });
  const partnerCount = useQuery(api.rbac.getProjectPartnerCount, { projectId });
  const loggedInUser = useQuery(api.auth.loggedInUser);
  const canAddCollaborators = useQuery(api.rbac.hasPermission, {
    permission: "add_collaborators",
    projectId,
  });
  const canRemoveCollaborators = useQuery(api.rbac.hasPermission, {
    permission: "remove_collaborators",
    projectId,
  });
  const canTransferPartnership = useQuery(api.rbac.hasPermission, {
    permission: "transfer_partnership",
    projectId,
  });
  const canChangeMemberRole = useQuery(api.rbac.hasPermission, {
    permission: "change_member_role",
    projectId,
  });

  // All members of the organization this project belongs to
  const allOrgUsers = useQuery(api.organizations.listAllUsersInProjectOrg, { projectId });

  const addCollaborator = useMutation(api.auditProjects.addProjectCollaborator);
  const removeCollaborator = useMutation(api.auditProjects.removeProjectCollaborator);
  const updateCollaboratorRole = useMutation(api.auditProjects.updateCollaboratorRole);
  const transferPartnership = useMutation(api.rbac.transferPartnership);

  // Filter out users already on the project so the dropdown only shows people not yet added
  const collaboratorIds = new Set((collaborators || []).map((c: any) => c._id));
  const availableToAdd = (allOrgUsers || []).filter((u: any) => !collaboratorIds.has(u._id));

  // When a user is selected, automatically apply their organization role
  const handleSelectUser = (userId: string) => {
    setSelectedUserId(userId as Id<"users">);
    if (!userId) return;
    // availableToAdd comes from listAllUsersInProjectOrg which spreads the user
    // record and adds orgRole from the organizationMembers table
    const user = (allOrgUsers || []).find((u: any) => u._id === userId);
    if (user?.orgRole) {
      setNewCollaboratorRole(user.orgRole as any);
    }
  };

  const handleAddCollaborator = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedUserId) {
      toast.error("Please select a team member");
      return;
    }
    try {
      await addCollaborator({ projectId, userId: selectedUserId as Id<"users">, role: newCollaboratorRole });
      setSelectedUserId("");
      setNewCollaboratorRole("auditor");
      setShowAddForm(false);
      toast.success("Team member added successfully");
    } catch (error: any) {
      toast.error(error.message || "Failed to add team member");
    }
  };

  const handleRemoveCollaborator = async (userId: Id<"users">) => {
    try {
      await removeCollaborator({ projectId, userId });
      toast.success("Team member removed");
    } catch (error: any) {
      toast.error(error.message || "Failed to remove team member");
    }
  };

  const handleRoleChange = async (userId: Id<"users">, newRole: string) => {
    try {
      await updateCollaboratorRole({
        projectId,
        userId,
        role: newRole as "partner" | "admin" | "senior_auditor" | "manager" | "auditor",
      });
      toast.success("Role updated successfully");
    } catch (error: any) {
      toast.error(error.message || "Failed to update role");
    }
  };

  const handleTransferPartnership = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!transferFrom || !transferTo) {
      toast.error("Please select both users");
      return;
    }
    try {
      await transferPartnership({
        projectId,
        fromUserId: transferFrom as Id<"users">,
        toUserId: transferTo as Id<"users">,
      });
      setShowTransferForm(false);
      setTransferFrom("");
      setTransferTo("");
      toast.success("Partnership transferred successfully");
    } catch (error: any) {
      toast.error(error.message || "Failed to transfer partnership");
    }
  };

  const partners = (collaborators || []).filter((c: any) => c.role === "partner");

  return (
    <div className="bg-white rounded-lg border border-gray-200 p-6 space-y-6">

      {/* Header */}
      <div className="flex justify-between items-center">
        <div>
          <h3 className="text-lg font-semibold text-gray-900">Team Members</h3>
          <p className="text-sm text-gray-500 mt-0.5">
            Partners: {partnerCount ?? "–"}/3 &nbsp;|&nbsp;
            Total: {collaborators?.length ?? "–"}
          </p>
        </div>
        <div className="flex gap-2">
          {canTransferPartnership && partners.length > 0 && (
            <button
              onClick={() => setShowTransferForm(!showTransferForm)}
              className="bg-purple-600 text-white px-3 py-2 rounded-md hover:bg-purple-700 text-sm"
            >
              Transfer Partnership
            </button>
          )}
          {canAddCollaborators && (
            <button
              onClick={() => { setShowAddForm(!showAddForm); setSelectedUserId(""); }}
              className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 text-sm"
            >
              Add Member
            </button>
          )}
        </div>
      </div>

      {/* Add Member Form — dropdown of org members not yet on the project */}
      {showAddForm && canAddCollaborators && (
        <div className="p-4 bg-gray-50 rounded-lg border border-gray-200">
          <h4 className="font-medium text-gray-900 mb-3">Add Team Member to Project</h4>

          {allOrgUsers === undefined ? (
            <div className="text-sm text-gray-400 py-2 flex items-center gap-2">
              <div className="animate-spin rounded-full h-4 w-4 border-b-2 border-blue-500" />
              Loading organization members…
            </div>
          ) : availableToAdd.length === 0 ? (
            <div className="text-sm text-gray-500 py-2">
              All organization members are already on this project.
            </div>
          ) : (
            <form onSubmit={handleAddCollaborator} className="space-y-4">
              {/* Member dropdown */}
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Select Member
                </label>
                <select
                  value={selectedUserId}
                  onChange={(e) => handleSelectUser(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 text-sm"
                >
                  <option value="">— Choose a member —</option>
                  {availableToAdd.map((u: any) => (
                    <option key={u._id} value={u._id}>
                      {u.name ? `${u.name} (${u.email})` : u.email}
                      {" · "}
                      {roleLabels[u.orgRole] || u.orgRole}
                    </option>
                  ))}
                </select>
                <p className="text-xs text-gray-400 mt-1">
                  Only members already in your organization are listed here.
                </p>
              </div>

              {/* Role — auto-filled from their org role, shown read-only */}
              {selectedUserId && (
                <div className="flex items-center gap-3 px-3 py-2 bg-gray-100 rounded-md">
                  <span className="text-sm text-gray-600 font-medium">Role:</span>
                  <span className={`px-2 py-0.5 text-xs font-semibold rounded-full ${roleColors[newCollaboratorRole] || "bg-gray-200 text-gray-700"}`}>
                    {roleLabels[newCollaboratorRole] || newCollaboratorRole}
                  </span>
                  <span className="text-xs text-gray-400">(carried over from organization)</span>
                </div>
              )}

              <div className="flex gap-3">
                <button
                  type="submit"
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 text-sm font-medium"
                >
                  Add to Project
                </button>
                <button
                  type="button"
                  onClick={() => setShowAddForm(false)}
                  className="bg-gray-200 text-gray-700 px-4 py-2 rounded-md hover:bg-gray-300 text-sm"
                >
                  Cancel
                </button>
              </div>
            </form>
          )}
        </div>
      )}

      {/* Transfer Partnership Form */}
      {showTransferForm && canTransferPartnership && (
        <div className="p-4 bg-purple-50 rounded-lg border border-purple-200">
          <h4 className="font-medium text-purple-900 mb-3">Transfer Partnership</h4>
          <form onSubmit={handleTransferPartnership} className="space-y-3">
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">Current Partner</label>
              <select
                value={transferFrom}
                onChange={(e) => setTransferFrom(e.target.value as Id<"users">)}
                className="w-full px-3 py-2 border border-gray-300 rounded-md text-sm"
              >
                <option value="">Select current partner…</option>
                {partners.map((p: any) => (
                  <option key={p._id} value={p._id}>
                    {p.name || p.email}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">Transfer To</label>
              <select
                value={transferTo}
                onChange={(e) => setTransferTo(e.target.value as Id<"users">)}
                className="w-full px-3 py-2 border border-gray-300 rounded-md text-sm"
              >
                <option value="">Select recipient…</option>
                {(collaborators || [])
                  .filter((c: any) => c.role !== "partner" && c._id !== transferFrom)
                  .map((c: any) => (
                    <option key={c._id} value={c._id}>
                      {c.name || c.email} ({roleLabels[c.role] || c.role})
                    </option>
                  ))}
              </select>
            </div>
            <div className="flex gap-2">
              <button type="submit" className="bg-purple-600 text-white px-4 py-2 rounded-md hover:bg-purple-700 text-sm">
                Transfer
              </button>
              <button type="button" onClick={() => setShowTransferForm(false)} className="bg-gray-200 text-gray-700 px-4 py-2 rounded-md hover:bg-gray-300 text-sm">
                Cancel
              </button>
            </div>
          </form>
        </div>
      )}

      {/* Current Collaborators List */}
      <div className="space-y-2">
        {(collaborators || []).map((collab: any) => (
          <div key={collab._id} className="flex items-center justify-between p-3 bg-gray-50 rounded-lg">
            <div className="flex items-center gap-3">
              <div className="w-8 h-8 bg-blue-600 text-white rounded-full flex items-center justify-center text-sm font-semibold">
                {collab.name?.charAt(0) || collab.email?.charAt(0) || "?"}
              </div>
              <div>
                <div className="font-medium text-gray-900 text-sm">{collab.name || "Unknown User"}</div>
                <div className="text-xs text-gray-500">{collab.email}</div>
              </div>
            </div>
            <div className="flex items-center gap-2">
              {canChangeMemberRole && collab._id !== loggedInUser?._id ? (
                <select
                  value={collab.role}
                  onChange={(e) => handleRoleChange(collab._id, e.target.value)}
                  className={`px-2 py-0.5 text-xs font-medium rounded-full border-0 cursor-pointer focus:outline-none focus:ring-2 focus:ring-offset-1 focus:ring-blue-500 ${roleColors[collab.role] || "bg-gray-100 text-gray-700"}`}
                >
                  {Object.entries(roleLabels).map(([value, label]) => (
                    <option key={value} value={value}>{label}</option>
                  ))}
                </select>
              ) : (
                <span className={`px-2 py-0.5 text-xs font-medium rounded-full ${roleColors[collab.role] || "bg-gray-100 text-gray-700"}`}>
                  {roleLabels[collab.role] || collab.role}
                </span>
              )}
              {canRemoveCollaborators && collab._id !== loggedInUser?._id && (
                <button
                  onClick={() => handleRemoveCollaborator(collab._id)}
                  className="text-red-600 hover:text-red-800 text-xs px-2 py-1 rounded hover:bg-red-50"
                >
                  Remove
                </button>
              )}
            </div>
          </div>
        ))}
        {(!collaborators || collaborators.length === 0) && (
          <p className="text-center py-6 text-gray-500 text-sm">
            No team members yet. Add collaborators to get started.
          </p>
        )}
      </div>

      {/* Role Reference */}
      <div className="p-4 bg-blue-50 rounded-lg">
        <h4 className="font-medium text-blue-900 mb-2 text-sm">Role Permissions</h4>
        <div className="space-y-1">
          {Object.entries(ROLE_DESCRIPTIONS).map(([role, desc]) => (
            <div key={role} className="flex gap-2 text-xs text-blue-800">
              <span className={`shrink-0 px-1.5 py-0.5 rounded-full font-medium ${roleColors[role]}`}>
                {roleLabels[role]}
              </span>
              <span>{desc}</span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}