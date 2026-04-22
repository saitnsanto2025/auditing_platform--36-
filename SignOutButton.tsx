"use client";
import { useAuthActions } from "@convex-dev/auth/react";
import { useConvexAuth } from "convex/react";

export function SignOutButton() {
  const { isAuthenticated } = useConvexAuth();
  const { signOut } = useAuthActions();

  if (!isAuthenticated) {
    return null;
  }

  return (
    <button
      className="px-4 py-2 rounded-lg text-sm font-semibold transition-all"
      style={{ background: "rgba(201,168,76,0.1)", color: "var(--primary)", border: "1px solid rgba(201,168,76,0.3)" }}
      onClick={() => void signOut()}
    >
      Sign out
    </button>
  );
}