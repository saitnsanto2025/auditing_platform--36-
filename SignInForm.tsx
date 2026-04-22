"use client";
import { useAuthActions } from "@convex-dev/auth/react";
import { useState } from "react";
import { toast } from "sonner";

export function SignInForm() {
  const { signIn } = useAuthActions();
  const [flow, setFlow] = useState<"signIn" | "signUp">("signIn");
  const [submitting, setSubmitting] = useState(false);

  return (
    <div
      className="w-full rounded-xl p-8"
      style={{
        background: "var(--surface-container-lowest)",
        boxShadow: "0 8px 32px -4px rgba(0,0,0,0.4)",
      }}
    >
      {/* Card header */}
      <div className="mb-6">
        <h2 className="text-xl font-bold" style={{ color: "#c9a84c", letterSpacing: "-0.02em" }}>
          {flow === "signIn" ? "Welcome back" : "Create account"}
        </h2>
        <p className="text-sm mt-1" style={{ color: "var(--on-surface-variant)" }}>
          {flow === "signIn"
            ? "Sign in to your audit workspace"
            : "Set up your audit workspace"}
        </p>
      </div>

      <form
        className="flex flex-col gap-3"
        onSubmit={(e) => {
          e.preventDefault();
          setSubmitting(true);
          const formData = new FormData(e.target as HTMLFormElement);
          formData.set("flow", flow);
          void signIn("password", formData)
            .then(() => {
              setSubmitting(false);
            })
            .catch((error) => {
              let toastTitle = "";
              if (error.message.includes("Invalid password")) {
                toastTitle = "Invalid password. Please try again.";
              } else {
                toastTitle =
                  flow === "signIn"
                    ? "Could not sign in, did you mean to sign up?"
                    : "Could not sign up, did you mean to sign in?";
              }
              toast.error(toastTitle);
              setSubmitting(false);
            });
        }}
      >
        <input
          className="auth-input-field"
          type="email"
          name="email"
          placeholder="Email address"
          required
        />
        <input
          className="auth-input-field"
          type="password"
          name="password"
          placeholder="Password"
          required
        />
        <button className="auth-button mt-1" type="submit" disabled={submitting}>
          {submitting ? "Please wait…" : flow === "signIn" ? "Sign in" : "Sign up"}
        </button>
      </form>

      {/* Toggle flow */}
      <div className="mt-4 text-center text-sm" style={{ color: "var(--on-surface-variant)" }}>
        {flow === "signIn" ? "Don't have an account? " : "Already have an account? "}
        <button
          type="button"
          className="font-semibold underline-offset-2 hover:underline transition-all"
          style={{ color: "var(--on-surface)" }}
          onClick={() => setFlow(flow === "signIn" ? "signUp" : "signIn")}
        >
          {flow === "signIn" ? "Sign up" : "Sign in"}
        </button>
      </div>

      {/* Divider */}
      <div className="flex items-center gap-3 my-5">
        <div className="flex-1 h-px" style={{ background: "rgba(201,168,76,0.2)" }} />
        <span className="text-xs font-medium" style={{ color: "var(--on-surface-variant)" }}>or</span>
        <div className="flex-1 h-px" style={{ background: "rgba(201,168,76,0.2)" }} />
      </div>

      {/* Anonymous sign in */}
      <button
        className="w-full py-3 rounded-lg text-sm font-semibold transition-all"
        style={{
          background: "var(--surface-container-high)",
          color: "var(--on-surface)",
          border: "1px solid rgba(201,168,76,0.2)",
        }}
        onMouseEnter={e => (e.currentTarget.style.background = "var(--surface-container-highest)")}
        onMouseLeave={e => (e.currentTarget.style.background = "var(--surface-container-high)")}
        onClick={() => void signIn("anonymous")}
      >
        Continue anonymously
      </button>
    </div>
  );
}