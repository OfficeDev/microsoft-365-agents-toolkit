// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { hooks } from "@feathersjs/hooks";
import { AzureCliCredential } from "@azure/identity";
import { err, FxError, ok, Result, SystemError, UserError } from "@microsoft/teamsfx-api";
import axios, { AxiosResponse } from "axios";
import { Service } from "typedi";
import {
  AzureScopes,
  getResourceServiceEndpoint,
  ResourceServiceType,
} from "../../../common/constants";
import {
  foundryRoleAssignmentScope,
  isFoundryDeploymentName,
  isFoundryProjectEndpoint,
  isFoundryProjectResourceId,
} from "../../../common/foundry";
import { getLocalizedString } from "../../../common/localizeUtils";
import { maskSecret } from "../../../common/stringUtils";
import { UserCancelError } from "../../../error/common";
import { DriverContext } from "../interface/commonArgs";
import { ExecutionResult, StepDriver } from "../interface/stepDriver";
import { addStartAndEndTelemetry } from "../middleware/addStartAndEndTelemetry";

const actionName = "foundry/prepare";
const roleWrite = "Microsoft.Authorization/roleAssignments/write";

interface FoundryPermission {
  actions: string[];
  notActions: string[];
}

interface FoundryModelConfiguration {
  projectEndpoint: string;
  modelDeploymentName: string;
  embeddingDeploymentName?: string;
}

type FoundryPrepareArgs = FoundryModelConfiguration &
  (
    | { target: "local" }
    | {
        target: "cloud";
        projectResourceId: string;
        rbacMode: "automatic" | "administrator-managed";
      }
  );
export interface FoundryPrepareDependencies {
  checkLocalIdentity(): Promise<void>;
  getPermissions(scope: string, context: DriverContext): Promise<FoundryPermission[] | undefined>;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function isPermission(value: unknown): value is FoundryPermission {
  return (
    isRecord(value) &&
    Array.isArray(value.actions) &&
    value.actions.every((item) => typeof item === "string") &&
    Array.isArray(value.notActions) &&
    value.notActions.every((item) => typeof item === "string")
  );
}

function validArgs(value: unknown): value is FoundryPrepareArgs {
  if (
    !isRecord(value) ||
    (value.target !== "local" && value.target !== "cloud") ||
    typeof value.projectEndpoint !== "string" ||
    !isFoundryProjectEndpoint(value.projectEndpoint) ||
    typeof value.modelDeploymentName !== "string" ||
    !isFoundryDeploymentName(value.modelDeploymentName) ||
    (value.embeddingDeploymentName !== undefined &&
      (typeof value.embeddingDeploymentName !== "string" ||
        !isFoundryDeploymentName(value.embeddingDeploymentName)))
  ) {
    return false;
  }
  if (value.target === "local") return true;
  if (
    typeof value.projectResourceId !== "string" ||
    !isFoundryProjectResourceId(value.projectResourceId) ||
    (value.rbacMode !== "automatic" && value.rbacMode !== "administrator-managed")
  ) {
    return false;
  }
  const projectParts = value.projectResourceId.split("/");
  const endpoint = new URL(value.projectEndpoint);
  return (
    projectParts[8].toLowerCase() === endpoint.hostname.split(".")[0].toLowerCase() &&
    projectParts[10].toLowerCase() === endpoint.pathname.split("/")[3].toLowerCase()
  );
}

function permits(pattern: string, operation: string): boolean {
  const expression = pattern
    .split("*")
    .map((part) => part.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
    .join(".*");
  return new RegExp(`^${expression}$`, "i").test(operation);
}

async function getPermissions(
  scope: string,
  context: DriverContext
): Promise<FoundryPermission[] | undefined> {
  const credential = await context.azureAccountProvider.getIdentityCredentialAsync();
  const token = await credential?.getToken(AzureScopes());
  if (!token) {
    throw new UserError({
      source: actionName,
      name: "FoundryProvisioningAuthenticationRequired",
      message: getLocalizedString("driver.foundry.provisioningAuthentication"),
    });
  }
  const managementEndpoint = getResourceServiceEndpoint(ResourceServiceType.Azure);
  const prefix = `${managementEndpoint}${scope}/providers/Microsoft.Authorization/permissions`;
  let next: string | undefined = `${prefix}?api-version=2022-04-01`;
  const result: FoundryPermission[] = [];
  const visited = new Set<string>();
  while (next) {
    if (!next.startsWith(`${prefix}?`) || visited.has(next)) {
      throw new Error("Invalid permissions pagination response.");
    }
    visited.add(next);
    try {
      const response: AxiosResponse<unknown> = await axios.get<unknown>(next, {
        headers: { Authorization: `Bearer ${token.token}` },
        maxRedirects: 0,
      });
      if (
        !isRecord(response.data) ||
        !Array.isArray(response.data.value) ||
        !response.data.value.every(isPermission) ||
        (response.data.nextLink !== undefined && typeof response.data.nextLink !== "string")
      ) {
        throw new Error("Invalid permissions response.");
      }
      result.push(...response.data.value);
      next = typeof response.data.nextLink === "string" ? response.data.nextLink : undefined;
    } catch (error) {
      if (axios.isAxiosError(error)) {
        if (error.response?.status === 403) return undefined;
        throw new Error(
          `Azure permissions request failed (${error.response?.status ?? error.code}).`
        );
      }
      throw error;
    }
  }
  return result;
}

export const foundryPrepareDependencies: FoundryPrepareDependencies = {
  async checkLocalIdentity(): Promise<void> {
    const token = await new AzureCliCredential().getToken("https://ai.azure.com/.default");
    if (!token) throw new Error("Azure CLI did not return an access token.");
  },
  getPermissions,
};

export async function prepareFoundryProject(
  args: unknown,
  context: DriverContext,
  dependencies: FoundryPrepareDependencies = foundryPrepareDependencies
): Promise<Result<Map<string, string>, FxError>> {
  if (!validArgs(args)) {
    return err(
      new UserError({
        source: actionName,
        name: "FoundryConfigurationInvalid",
        message: getLocalizedString("driver.foundry.configurationInvalid"),
      })
    );
  }
  const outputs = new Map<string, string>([
    ["FOUNDRY_PROJECT_ENDPOINT", args.projectEndpoint],
    ["FOUNDRY_MODEL_DEPLOYMENT_NAME", args.modelDeploymentName],
  ]);
  if (args.embeddingDeploymentName) {
    outputs.set("FOUNDRY_EMBEDDING_DEPLOYMENT_NAME", args.embeddingDeploymentName);
  }
  if (args.target === "local") {
    try {
      await dependencies.checkLocalIdentity();
      return ok(outputs);
    } catch (error) {
      return err(
        new UserError({
          source: actionName,
          name: "FoundryLocalAuthenticationFailed",
          message: getLocalizedString("driver.foundry.localAuthentication"),
          error,
        })
      );
    }
  }
  const scope = foundryRoleAssignmentScope(args.projectResourceId, args.embeddingDeploymentName);
  let mode = args.rbacMode;
  if (mode === "automatic") {
    context.logProvider.info(getLocalizedString("driver.foundry.automaticPermission"));
    let permissions: FoundryPermission[] | undefined;
    try {
      permissions = await dependencies.getPermissions(scope, context);
    } catch (error) {
      return err(
        new SystemError({
          source: actionName,
          name: "FoundryPermissionCheckFailed",
          message: getLocalizedString("driver.foundry.permissionCheckFailed"),
          error,
        })
      );
    }
    const allowed = permissions?.some(
      (permission) =>
        permission.actions.some((action) => permits(action, roleWrite)) &&
        !permission.notActions.some((action) => permits(action, roleWrite))
    );
    if (!allowed) {
      if (context.nonInteractive || !context.ui) {
        return err(
          new UserError({
            source: actionName,
            name: "FoundryRoleAssignmentPermissionRequired",
            message: getLocalizedString("driver.foundry.assignmentPermissionRequired", scope),
          })
        );
      }
      const choice = await context.ui.selectOption({
        name: "foundry-rbac-recovery",
        title: getLocalizedString("driver.foundry.assignmentPermissionRequired", scope),
        options: [
          {
            id: "administrator-managed",
            label: getLocalizedString("driver.foundry.administratorManagedLabel"),
          },
          { id: "cancel", label: getLocalizedString("driver.foundry.cancel") },
        ],
      });
      if (choice.isErr()) return err(choice.error);
      const selected = choice.value.result;
      const id = typeof selected === "string" ? selected : selected?.id;
      if (id !== "administrator-managed") return err(new UserCancelError());
      mode = "administrator-managed";
    }
  }
  outputs.set("FOUNDRY_PROJECT_RESOURCE_ID", args.projectResourceId);
  outputs.set("FOUNDRY_ROLE_ASSIGNMENT_SCOPE", scope);
  outputs.set("FOUNDRY_RBAC_MODE", mode);
  outputs.set("FOUNDRY_MANAGE_ROLE_ASSIGNMENTS", mode === "automatic" ? "true" : "false");
  if (mode === "administrator-managed") {
    context.logProvider.warning(getLocalizedString("driver.foundry.administratorPending"));
  }
  return ok(outputs);
}

@Service(actionName)
export class FoundryPrepareDriver implements StepDriver {
  readonly description = getLocalizedString("driver.foundry.description");
  readonly progressTitle = getLocalizedString("driver.foundry.progress");

  @hooks([addStartAndEndTelemetry(actionName, actionName)])
  async execute(
    args: unknown,
    context: DriverContext,
    outputEnvVarNames?: Map<string, string>
  ): Promise<ExecutionResult> {
    const result = await prepareFoundryProject(args, context);
    if (result.isErr()) {
      context.logProvider.error(maskSecret(result.error.message));
      return { result, summaries: [] };
    }
    const outputs = new Map<string, string>();
    for (const [key, value] of result.value) {
      outputs.set(outputEnvVarNames?.get(key) ?? key, value);
    }
    return {
      result: ok(outputs),
      summaries: [getLocalizedString("driver.foundry.summary")],
    };
  }
}
