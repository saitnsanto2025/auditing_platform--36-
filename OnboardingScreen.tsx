import { useState } from "react";
import { useMutation, useQuery } from "convex/react";
import { api } from "../../convex/_generated/api";
import { toast } from "sonner";

export function OnboardingScreen() {
  const [showCreateForm, setShowCreateForm] = useState(false);
  const [orgName, setOrgName] = useState("");
  const [orgDescription, setOrgDescription] = useState("");
  const [isCreating, setIsCreating] = useState(false);

  const user = useQuery(api.auth.loggedInUser);
  const createOrganization = useMutation(api.organizations.createOrganization);

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!orgName.trim()) {
      toast.error("Please enter an organization name");
      return;
    }
    setIsCreating(true);
    try {
      await createOrganization({ name: orgName.trim(), description: orgDescription.trim() || undefined });
      toast.success(`Organization "${orgName}" created! You are now a Partner.`);
      setShowCreateForm(false);
    } catch (error: any) {
      toast.error(error.message || "Failed to create organization");
    } finally {
      setIsCreating(false);
    }
  };

  return (
    <div className="min-h-[80vh] flex items-center justify-center px-4">
      <div className="max-w-lg w-full text-center space-y-8">

        {/* Icon */}
        <div className="flex justify-center">
          <div
            className="w-20 h-20 rounded-full flex items-center justify-center primary-gradient"
          >
            <svg className="w-9 h-9 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={1.5}
                d="M19 21V5a2 2 0 00-2-2H7a2 2 0 00-2 2v16m14 0h2m-2 0h-5m-9 0H3m2 0h5M9 7h1m-1 4h1m4-4h1m-1 4h1m-5 10v-5a1 1 0 011-1h2a1 1 0 011 1v5m-4 0h4" />
            </svg>
          </div>
        </div>

        {/* Welcome */}
        <div>
          <h1
            className="text-3xl font-bold"
            style={{ color: "var(--on-surface)", letterSpacing: "-0.02em" }}
          >
            Welcome{user?.name ? `, ${user.name}` : ""}!
          </h1>
          <p className="mt-3 text-base" style={{ color: "var(--on-surface-variant)" }}>
            You're not part of any organization yet. Create one to get started, or wait for
            a Partner or Admin to invite you.
          </p>
        </div>

        {!showCreateForm ? (
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            {/* Create org */}
            <button
              onClick={() => setShowCreateForm(true)}
              className="flex flex-col items-center p-6 rounded-lg text-left transition-all group"
              style={{
                background: "var(--surface-container-lowest)",
                boxShadow: "0 2px 8px -2px rgba(0,0,0,0.3)",
              }}
              onMouseEnter={e => (e.currentTarget.style.boxShadow = "0 8px 24px -4px rgba(201,168,76,0.15)")}
              onMouseLeave={e => (e.currentTarget.style.boxShadow = "0 2px 8px -2px rgba(0,0,0,0.3)")}
            >
              <div
                className="w-12 h-12 rounded-full flex items-center justify-center mb-3 primary-gradient"
              >
                <svg className="w-5 h-5 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 4v16m8-8H4" />
                </svg>
              </div>
              <h3 className="font-semibold text-sm" style={{ color: "var(--on-surface)" }}>
                Create Organization
              </h3>
              <p className="text-xs mt-1 text-center" style={{ color: "var(--on-surface-variant)" }}>
                Start a new audit firm. You'll be assigned as <strong>Partner</strong>.
              </p>
            </button>

            {/* Wait for invite */}
            <div
              className="flex flex-col items-center p-6 rounded-lg text-left"
              style={{
                background: "var(--surface-container-lowest)",
                boxShadow: "0 2px 8px -2px rgba(0,0,0,0.25)",
              }}
            >
              <div
                className="w-12 h-12 rounded-full flex items-center justify-center mb-3"
                style={{ background: "var(--surface-container-high)" }}
              >
                <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"
                  style={{ color: "var(--on-surface-variant)" }}
                >
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2}
                    d="M3 8l7.89 5.26a2 2 0 002.22 0L21 8M5 19h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v10a2 2 0 002 2z" />
                </svg>
              </div>
              <h3 className="font-semibold text-sm" style={{ color: "var(--on-surface)" }}>
                Wait for Invitation
              </h3>
              <p className="text-xs mt-1 text-center" style={{ color: "var(--on-surface-variant)" }}>
                Ask a Partner or Admin to invite you via:
                <span className="block font-semibold mt-1 break-all" style={{ color: "var(--on-surface)" }}>
                  {user?.email}
                </span>
              </p>
            </div>
          </div>
        ) : (
          <div
            className="rounded-lg p-6 text-left"
            style={{
              background: "var(--surface-container-lowest)",
              boxShadow: "0 8px 24px -4px rgba(0,0,0,0.35)",
            }}
          >
            <h2 className="text-xl font-bold mb-5" style={{ color: "var(--on-surface)", letterSpacing: "-0.01em" }}>
              Create Your Organization
            </h2>
            <form onSubmit={handleCreate} className="space-y-4">
              <div>
                <label className="block text-xs uppercase tracking-widest font-bold mb-2" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
                  Organization Name <span style={{ color: "var(--primary)" }}>*</span>
                </label>
                <input
                  type="text"
                  value={orgName}
                  onChange={e => setOrgName(e.target.value)}
                  className="w-full px-4 py-3 rounded-lg outline-none transition-all text-sm font-medium"
                  style={{
                    background: "var(--surface-container-high)",
                    color: "var(--on-surface)",
                    border: "none",
                  }}
                  onFocus={e => {
                    e.currentTarget.style.background = "var(--surface-container-highest)";
                    e.currentTarget.style.boxShadow = "0 0 0 2px rgba(201,168,76,0.3)";
                  }}
                  onBlur={e => {
                    e.currentTarget.style.background = "var(--surface-container-high)";
                    e.currentTarget.style.boxShadow = "none";
                  }}
                  placeholder="e.g. Acme Audit Partners"
                  autoFocus
                />
              </div>
              <div>
                <label className="block text-xs uppercase tracking-widest font-bold mb-2" style={{ color: "var(--on-surface-variant)", opacity: 0.7 }}>
                  Description <span style={{ color: "var(--on-surface-variant)", opacity: 0.5 }}>(optional)</span>
                </label>
                <textarea
                  value={orgDescription}
                  onChange={e => setOrgDescription(e.target.value)}
                  rows={2}
                  className="w-full px-4 py-3 rounded-lg outline-none transition-all text-sm font-medium resize-none"
                  style={{
                    background: "var(--surface-container-high)",
                    color: "var(--on-surface)",
                    border: "none",
                  }}
                  onFocus={e => {
                    e.currentTarget.style.background = "var(--surface-container-highest)";
                    e.currentTarget.style.boxShadow = "0 0 0 2px rgba(201,168,76,0.3)";
                  }}
                  onBlur={e => {
                    e.currentTarget.style.background = "var(--surface-container-high)";
                    e.currentTarget.style.boxShadow = "none";
                  }}
                  placeholder="Brief description of your organization"
                />
              </div>

              <div
                className="rounded-lg p-3 text-xs"
                style={{ background: "var(--surface-container-low)", color: "var(--on-surface-variant)" }}
              >
                <strong style={{ color: "var(--on-surface)" }}>Note:</strong> You will automatically become a{" "}
                <strong style={{ color: "var(--on-surface)" }}>Partner</strong> of this organization with full access.
              </div>

              <div className="flex gap-3 pt-2">
                <button
                  type="button"
                  onClick={() => setShowCreateForm(false)}
                  className="flex-1 px-4 py-2.5 rounded-lg text-sm font-semibold transition-colors"
                  style={{ background: "var(--surface-container-high)", color: "var(--on-surface-variant)" }}
                  onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-highest)")}
                  onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
                >
                  Back
                </button>
                <button
                  type="submit"
                  disabled={isCreating}
                  className="flex-1 px-4 py-2.5 rounded-lg text-sm font-semibold text-white transition-all primary-gradient disabled:opacity-50"
                >
                  {isCreating ? "Creating…" : "Create Organization"}
                </button>
              </div>
            </form>
          </div>
        )}
      </div>
    </div>
  );
}