/* eslint-disable */
/**
 * Generated `api` utility.
 *
 * THIS CODE IS AUTOMATICALLY GENERATED.
 *
 * To regenerate, run `npx convex dev`.
 * @module
 */

import type * as auditPlanning from "../auditPlanning.js";
import type * as auditProjects from "../auditProjects.js";
import type * as auditReports from "../auditReports.js";
import type * as auth from "../auth.js";
import type * as brainstormingSessions from "../brainstormingSessions.js";
import type * as documents from "../documents.js";
import type * as email from "../email.js";
import type * as http from "../http.js";
import type * as invitations from "../invitations.js";
import type * as migrations from "../migrations.js";
import type * as organizations from "../organizations.js";
import type * as rbac from "../rbac.js";
import type * as riskConfirmations from "../riskConfirmations.js";
import type * as riskTemplates from "../riskTemplates.js";
import type * as router from "../router.js";
import type * as trialBalance from "../trialBalance.js";

import type {
  ApiFromModules,
  FilterApi,
  FunctionReference,
} from "convex/server";

declare const fullApi: ApiFromModules<{
  auditPlanning: typeof auditPlanning;
  auditProjects: typeof auditProjects;
  auditReports: typeof auditReports;
  auth: typeof auth;
  brainstormingSessions: typeof brainstormingSessions;
  documents: typeof documents;
  email: typeof email;
  http: typeof http;
  invitations: typeof invitations;
  migrations: typeof migrations;
  organizations: typeof organizations;
  rbac: typeof rbac;
  riskConfirmations: typeof riskConfirmations;
  riskTemplates: typeof riskTemplates;
  router: typeof router;
  trialBalance: typeof trialBalance;
}>;

/**
 * A utility for referencing Convex functions in your app's public API.
 *
 * Usage:
 * ```js
 * const myFunctionReference = api.myModule.myFunction;
 * ```
 */
export declare const api: FilterApi<
  typeof fullApi,
  FunctionReference<any, "public">
>;

/**
 * A utility for referencing Convex functions in your app's internal API.
 *
 * Usage:
 * ```js
 * const myFunctionReference = internal.myModule.myFunction;
 * ```
 */
export declare const internal: FilterApi<
  typeof fullApi,
  FunctionReference<any, "internal">
>;

export declare const components: {};
