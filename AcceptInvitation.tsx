import { useState } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../convex/_generated/api";
import { Id } from "../../convex/_generated/dataModel";
import { toast } from "sonner";

export function AcceptInvitation() {
  const [processingId, setProcessingId] = useState<Id<"invitations"> | null>(null);

  const invitations = useQuery(api.invitations.getUserInvitations);
  const acceptInvitation = useMutation(api.invitations.acceptInvitation);
  const declineInvitation = useMutation(api.invitations.declineInvitation);

  const handleAccept = async (invitationId: Id<"invitations">) => {
    setProcessingId(invitationId);
    try {
      await acceptInvitation({ invitationId });
      toast.success("Invitation accepted! Welcome to the organization.");
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Failed to accept invitation");
    } finally {
      setProcessingId(null);
    }
  };

  const handleDecline = async (invitationId: Id<"invitations">) => {
    setProcessingId(invitationId);
    try {
      await declineInvitation({ invitationId });
      toast.success("Invitation declined.");
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Failed to decline invitation");
    } finally {
      setProcessingId(null);
    }
  };

  if (!invitations || invitations.length === 0) {
    return null;
  }

  return (
    <div className="min-h-[80vh] flex items-center justify-center px-4">
      <div className="max-w-md w-full space-y-8">
        {/* Header */}
        <div className="text-center">
          <div
            className="w-16 h-16 rounded-full flex items-center justify-center mx-auto mb-5 primary-gradient"
          >
            <svg className="w-7 h-7 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={1.5}
                d="M3 8l7.89 5.26a2 2 0 002.22 0L21 8M5 19h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v10a2 2 0 002 2z" />
            </svg>
          </div>
          <h2
            className="text-3xl font-bold"
            style={{ color: "var(--on-surface)", letterSpacing: "-0.02em" }}
          >
            Organization Invitations
          </h2>
          <p className="mt-2 text-sm" style={{ color: "var(--on-surface-variant)" }}>
            You have been invited to join the following organization{invitations.length > 1 ? "s" : ""}
          </p>
        </div>

        {/* Invitation cards */}
        <div className="space-y-4">
          {invitations.map((invitation) => {
            const isProcessing = processingId === invitation._id;
            return (
              <div
                key={invitation._id}
                className="rounded-xl p-6"
                style={{
                  background: "var(--surface-container-lowest)",
                  boxShadow: "0 4px 24px -4px rgba(0,0,0,0.4)",
                  border: "1px solid rgba(201,168,76,0.15)",
                }}
              >
                {/* Org name & description */}
                <div className="mb-5">
                  <h3
                    className="text-lg font-bold"
                    style={{ color: "var(--on-surface)", letterSpacing: "-0.01em" }}
                  >
                    {invitation.organization?.name}
                  </h3>
                  {invitation.organization?.description && (
                    <p className="text-sm mt-1" style={{ color: "var(--on-surface-variant)" }}>
                      {invitation.organization.description}
                    </p>
                  )}
                </div>

                {/* Meta rows */}
                <div
                  className="rounded-lg p-4 mb-5 space-y-2"
                  style={{ background: "var(--surface-container-low)" }}
                >
                  {[
                    {
                      label: "Role",
                      value: invitation.role.replace(/_/g, " "),
                      highlight: true,
                    },
                    {
                      label: "Invited by",
                      value: invitation.inviter?.name || invitation.inviter?.email || "Unknown",
                      highlight: false,
                    },
                    {
                      label: "Expires",
                      value: new Date(invitation.expiresAt).toLocaleDateString(),
                      highlight: false,
                    },
                  ].map(({ label, value, highlight }) => (
                    <div key={label} className="flex justify-between text-sm">
                      <span style={{ color: "var(--on-surface-variant)" }}>{label}</span>
                      <span
                        className="font-semibold capitalize"
                        style={{ color: highlight ? "#c9a84c" : "var(--on-surface)" }}
                      >
                        {value}
                      </span>
                    </div>
                  ))}
                </div>

                {/* Action buttons */}
                <div className="flex gap-3">
                  <button
                    onClick={() => handleAccept(invitation._id)}
                    disabled={isProcessing}
                    className="flex-1 py-2.5 rounded-lg text-sm font-semibold text-white transition-all primary-gradient disabled:opacity-50 disabled:cursor-not-allowed"
                    style={{ boxShadow: isProcessing ? "none" : "0 2px 12px rgba(201,168,76,0.25)" }}
                  >
                    {isProcessing ? "Processing…" : "Accept"}
                  </button>
                  <button
                    onClick={() => handleDecline(invitation._id)}
                    disabled={isProcessing}
                    className="flex-1 py-2.5 rounded-lg text-sm font-semibold transition-all disabled:opacity-50 disabled:cursor-not-allowed"
                    style={{
                      background: "var(--surface-container-high)",
                      color: "var(--on-surface-variant)",
                    }}
                    onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-highest)")}
                    onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
                  >
                    Decline
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}