import { useState } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { toast } from "sonner";

interface OrganizationManagementProps {
  organizationId: Id<"organizations">;
}

export function OrganizationManagement({ organizationId }: OrganizationManagementProps) {
  const [showInviteModal, setShowInviteModal] = useState(false);
  const [inviteEmail, setInviteEmail] = useState("");
  const [inviteRole, setInviteRole] = useState<"partner" | "admin" | "senior_auditor" | "manager" | "auditor">("auditor");
  const [isInviting, setIsInviting] = useState(false);
  const [editingRoleUserId, setEditingRoleUserId] = useState<Id<"users"> | null>(null);
  const [editingRole, setEditingRole] = useState<"partner" | "admin" | "senior_auditor" | "manager" | "auditor">("auditor");

  const organization = useQuery(api.organizations.getOrganization, { organizationId });
  const members = useQuery(api.organizations.listOrganizationMembers, { organizationId });
  const invitations = useQuery(api.invitations.getOrganizationInvitations, { organizationId });
  
  // Only Partner/Admin/Super Admin can invite or remove
  const canInvite = organization &&
    ["partner", "admin", "super_admin"].includes((organization as any).userRole);

  // Only Partner/Super Admin can change roles
  const canChangeRoles = organization &&
    ["partner", "super_admin"].includes((organization as any).userRole);
  
  const sendInvitation = useMutation(api.invitations.sendInvitation);
  const cancelInvitation = useMutation(api.invitations.cancelInvitation);
  const removeOrganizationMember = useMutation(api.organizations.removeOrganizationMember);
  const updateMemberRole = useMutation(api.organizations.updateMemberRole);

  const handleSendInvitation = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!inviteEmail.trim()) return;

    setIsInviting(true);
    try {
      await sendInvitation({
        organizationId,
        email: inviteEmail.trim(),
        role: inviteRole,
      });
      toast.success("Invitation sent successfully!");
      setInviteEmail("");
      setShowInviteModal(false);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Failed to send invitation");
    } finally {
      setIsInviting(false);
    }
  };

  const handleCancelInvitation = async (invitationId: Id<"invitations">) => {
    try {
      await cancelInvitation({ invitationId });
      toast.success("Invitation cancelled");
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Failed to cancel invitation");
    }
  };

  const handleRemoveMember = async (userId: Id<"users">) => {
    if (!confirm("Are you sure you want to remove this member?")) return;
    
    try {
      await removeOrganizationMember({ organizationId, userId });
      toast.success("Member removed successfully");
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Failed to remove member");
    }
  };

  const handleUpdateRole = async (userId: Id<"users">) => {
    try {
      await updateMemberRole({ organizationId, userId, role: editingRole });
      toast.success("Role updated successfully");
      setEditingRoleUserId(null);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Failed to update role");
    }
  };

  const getRoleColor = (role: string) => {
    const colors = {
      partner: "bg-purple-100 text-purple-800",
      admin: "bg-red-100 text-red-800",
      senior_auditor: "bg-blue-100 text-blue-800",
      manager: "bg-green-100 text-green-800",
      auditor: "bg-gray-100 text-gray-800",
    };
    return colors[role as keyof typeof colors] || "bg-gray-100 text-gray-800";
  };

  if (!organization) {
    return <div>Loading...</div>;
  }

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-gray-900">{organization.name}</h2>
          <p className="text-gray-600">{organization.description}</p>
        </div>
        <div className="flex items-center gap-3">
          <span className="text-sm text-gray-500">{(organization as any).userRole?.replace(/_/g, " ")}</span>
          {canInvite && (
            <button
              onClick={() => setShowInviteModal(true)}
              className="bg-blue-600 text-white px-4 py-2 rounded-lg hover:bg-blue-700 transition-colors text-sm font-medium"
            >
              Invite Member
            </button>
          )}
        </div>
      </div>

      {/* Members Section */}
      <div className="bg-white rounded-lg shadow">
        <div className="px-6 py-4 border-b border-gray-200">
          <h3 className="text-lg font-medium text-gray-900">Members</h3>
        </div>
        <div className="divide-y divide-gray-200">
          {members?.map((member) => (
            <div key={member._id} className="px-6 py-4 flex items-center justify-between">
              <div className="flex items-center space-x-3">
                <div className="flex-shrink-0">
                  <div className="h-10 w-10 rounded-full bg-gray-300 flex items-center justify-center">
                    <span className="text-sm font-medium text-gray-700">
                      {member.name?.charAt(0) || member.email?.charAt(0) || "?"}
                    </span>
                  </div>
                </div>
                <div>
                  <p className="text-sm font-medium text-gray-900">
                    {member.name || member.email}
                  </p>
                  <p className="text-sm text-gray-500">{member.email}</p>
                </div>
              </div>
              <div className="flex items-center space-x-3">
                {editingRoleUserId === member._id ? (
                  <>
                    <select
                      value={editingRole}
                      onChange={(e) => setEditingRole(e.target.value as typeof editingRole)}
                      className="text-sm border border-gray-300 rounded px-2 py-1 focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="auditor">Auditor</option>
                      <option value="manager">Manager</option>
                      <option value="senior_auditor">Senior Auditor</option>
                      <option value="admin">Admin</option>
                      <option value="partner">Partner</option>
                    </select>
                    <button
                      onClick={() => handleUpdateRole(member._id)}
                      className="text-blue-600 hover:text-blue-800 text-sm font-medium"
                    >
                      Save
                    </button>
                    <button
                      onClick={() => setEditingRoleUserId(null)}
                      className="text-gray-500 hover:text-gray-700 text-sm"
                    >
                      Cancel
                    </button>
                  </>
                ) : (
                  <>
                    <span className={`px-2 py-1 text-xs font-medium rounded-full ${getRoleColor(member.role)}`}>
                      {member.role.replace(/_/g, " ")}
                    </span>
                    {canChangeRoles && (
                      <button
                        onClick={() => { setEditingRoleUserId(member._id); setEditingRole(member.role as typeof editingRole); }}
                        className="text-blue-600 hover:text-blue-800 text-sm"
                      >
                        Edit Role
                      </button>
                    )}
                    {canInvite && (
                      <button
                        onClick={() => handleRemoveMember(member._id)}
                        className="text-red-600 hover:text-red-800 text-sm"
                      >
                        Remove
                      </button>
                    )}
                  </>
                )}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Pending Invitations */}
      {invitations && invitations.length > 0 && (
        <div className="bg-white rounded-lg shadow">
          <div className="px-6 py-4 border-b border-gray-200">
            <h3 className="text-lg font-medium text-gray-900">Pending Invitations</h3>
          </div>
          <div className="divide-y divide-gray-200">
            {invitations
              .filter(inv => inv.status === "pending")
              .map((invitation) => (
                <div key={invitation._id} className="px-6 py-4 flex items-center justify-between">
                  <div>
                    <p className="text-sm font-medium text-gray-900">{invitation.email}</p>
                    <p className="text-sm text-gray-500">
                      Invited as {invitation.role.replace(/_/g, ' ')} by {invitation.inviter?.name}
                    </p>
                  </div>
                  <div className="flex items-center space-x-3">
                    <span className="px-2 py-1 text-xs font-medium rounded-full bg-yellow-100 text-yellow-800">
                      Pending
                    </span>
                    <button
                      onClick={() => handleCancelInvitation(invitation._id)}
                      className="text-red-600 hover:text-red-800 text-sm"
                    >
                      Cancel
                    </button>
                  </div>
                </div>
              ))}
          </div>
        </div>
      )}

      {/* Invite Modal */}
      {showInviteModal && (
        <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50">
          <div className="bg-white rounded-lg p-6 w-full max-w-md">
            <h3 className="text-lg font-medium text-gray-900 mb-4">Invite Member</h3>
            <form onSubmit={handleSendInvitation} className="space-y-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Email Address
                </label>
                <input
                  type="email"
                  value={inviteEmail}
                  onChange={(e) => setInviteEmail(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="user@example.com"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Role
                </label>
                <select
                  value={inviteRole}
                  onChange={(e) => setInviteRole(e.target.value as any)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                >
                  <option value="auditor">Auditor</option>
                  <option value="manager">Manager</option>
                  <option value="senior_auditor">Senior Auditor</option>
                  <option value="admin">Admin</option>
                  <option value="partner">Partner</option>
                </select>
              </div>
              <div className="flex space-x-3 pt-4">
                <button
                  type="submit"
                  disabled={isInviting}
                  className="flex-1 bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors disabled:opacity-50"
                >
                  {isInviting ? "Sending..." : "Send Invitation"}
                </button>
                <button
                  type="button"
                  onClick={() => setShowInviteModal(false)}
                  className="flex-1 bg-gray-300 text-gray-700 px-4 py-2 rounded-md hover:bg-gray-400 transition-colors"
                >
                  Cancel
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}