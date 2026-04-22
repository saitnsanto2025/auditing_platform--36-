import { Authenticated, Unauthenticated, useQuery } from "convex/react";
import { api } from "../convex/_generated/api";
import { SignInForm } from "./SignInForm";
import { SignOutButton } from "./SignOutButton";
import { Toaster } from "sonner";
import { AuditDashboard } from "./components/AuditDashboard";
import { AcceptInvitation } from "./components/AcceptInvitation";
import { OnboardingScreen } from "./components/OnboardingScreen";
const NEXUS_LOGO = "https://raw.githubusercontent.com/saitnsanto2025/nexus-automations/refs/heads/main/ChatGPT%20Image%20Dec%2031%2C%202025%2C%2010_29_34%20AM.png";

export default function App() {
  return (
    <div className="min-h-screen flex flex-col" style={{ background: "var(--surface)" }}>
      {/* Top Nav — dark glass header */}
      <header
        className="sticky top-0 z-10 h-16 flex justify-between items-center px-8 glass-panel"
        style={{ borderBottom: "1px solid rgba(201,168,76,0.2)", boxShadow: "0 2px 20px rgba(0,0,0,0.4)" }}
      >
        <div className="flex items-center gap-3">
          {/* NexusAutomation Logo */}
          <img
            src={NEXUS_LOGO}
            alt="NexusAutomation"
            className="h-10 w-auto object-contain"
            style={{ filter: "drop-shadow(0 2px 6px rgba(201,168,76,0.3))" }}
          />
          <div className="w-px h-8 mx-1" style={{ background: "rgba(201,168,76,0.25)" }} />
          <div>
            <h2
              className="text-sm font-bold tracking-wide uppercase"
              style={{ color: "#c9a84c", letterSpacing: "0.08em", fontFamily: "'Syne', sans-serif" }}
            >
              Imara Workforce
            </h2>
            <p className="text-xs" style={{ color: "var(--on-surface-variant)", opacity: 0.8 }}>
              Professional Platform
            </p>
          </div>
        </div>
        <Authenticated>
          <SignOutButton />
        </Authenticated>
      </header>

      <main className="flex-1">
        <Content />
      </main>
      <Toaster richColors position="top-right" theme="dark" />
    </div>
  );
}

function Content() {
  const loggedInUser = useQuery(api.auth.loggedInUser);
  const membershipStatus = useQuery(api.organizations.getUserMembershipStatus);

  if (loggedInUser === undefined || membershipStatus === undefined) {
    return (
      <div className="flex justify-center items-center min-h-[60vh]">
        <div className="flex flex-col items-center gap-3">
          <div
            className="animate-spin rounded-full h-10 w-10 border-b-2"
            style={{ borderColor: "var(--primary)" }}
          ></div>
          <p className="text-sm" style={{ color: "var(--on-surface-variant)" }}>Loading…</p>
        </div>
      </div>
    );
  }

  return (
    <div className="max-w-7xl mx-auto px-6 py-8" style={{ paddingLeft: "2.75rem", paddingRight: "1.75rem" }}>
      <Authenticated>
        <AuthenticatedContent membershipStatus={membershipStatus} />
      </Authenticated>
      <Unauthenticated>
        {/* Sign-in landing */}
        <div className="flex flex-col items-center justify-center min-h-[78vh] gap-12">
          <div className="text-center">
            {/* Logo centered on landing */}
            <div className="flex justify-center mb-8">
              <img
                src={NEXUS_LOGO}
                alt="NexusAutomation"
                className="h-28 w-auto object-contain"
                style={{ filter: "drop-shadow(0 4px 16px rgba(201,168,76,0.4))" }}
              />
            </div>
            <p
              className="text-xs uppercase tracking-widest font-bold mb-3"
              style={{ color: "var(--primary)", letterSpacing: "0.18em" }}
            >
              Professional Audit Platform
            </p>
            <h1
              className="text-5xl font-bold mb-4"
              style={{ color: "#c9a84c", letterSpacing: "-0.02em", lineHeight: 1.15 }}
            >
              Audit work,<br />
              <span style={{ color: "#c9a84c" }}>done right.</span>
            </h1>
            <p className="text-base max-w-md mx-auto" style={{ color: "var(--on-surface-variant)" }}>
              Streamline your engagements from trial balance all the way through to final report.
            </p>
          </div>
          <div className="w-full max-w-sm">
            <SignInForm />
          </div>
        </div>
      </Unauthenticated>
    </div>
  );
}

function AuthenticatedContent({
  membershipStatus,
}: {
  membershipStatus: { hasMembership: boolean; pendingInvitations: number; isSuperAdmin?: boolean } | null;
}) {
  const pendingInvitations = useQuery(api.invitations.getUserInvitations);

  if (pendingInvitations === undefined) {
    return (
      <div className="flex justify-center items-center min-h-[60vh]">
        <div
          className="animate-spin rounded-full h-10 w-10 border-b-2"
          style={{ borderColor: "var(--primary)" }}
        />
      </div>
    );
  }

  if (pendingInvitations.length > 0) {
    return <AcceptInvitation />;
  }

  if (membershipStatus && !membershipStatus.hasMembership) {
    return <OnboardingScreen />;
  }

  return <AuditDashboard />;
}