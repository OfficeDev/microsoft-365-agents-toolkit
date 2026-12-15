// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { err, ok, Platform } from "@microsoft/teamsfx-api";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  FoundryPrepareDependencies,
  FoundryPrepareDriver,
  foundryPrepareDependencies,
  prepareFoundryProject,
} from "../../src/component/driver/foundry/prepare";
import { DriverContext } from "../../src/component/driver/interface/commonArgs";
import { UserCancelError } from "../../src/error/common";
import {
  MockedAzureAccountProvider,
  MockedM365Provider,
  MockLogProvider,
  MockUserInteraction,
} from "../core/utils";

const endpoint = "https://example.services.ai.azure.com/api/projects/test-project";
const projectId =
  "/subscriptions/00000000-0000-0000-0000-000000000001/resourceGroups/foundry-rg/providers/Microsoft.CognitiveServices/accounts/example/projects/test-project";
const local = { target: "local", projectEndpoint: endpoint, modelDeploymentName: "chat" };
const cloud = {
  ...local,
  target: "cloud",
  projectResourceId: projectId,
  rbacMode: "automatic",
};

function context(interactive = false): DriverContext {
  return {
    azureAccountProvider: new MockedAzureAccountProvider(),
    m365TokenProvider: new MockedM365Provider(),
    logProvider: new MockLogProvider(),
    ui: interactive ? new MockUserInteraction() : undefined,
    progressBar: undefined,
    projectPath: process.cwd(),
    platform: Platform.VSCode,
    nonInteractive: !interactive,
  };
}

function dependencies(): FoundryPrepareDependencies {
  return {
    checkLocalIdentity: vi.fn().mockResolvedValue(undefined),
    getPermissions: vi
      .fn()
      .mockResolvedValue([
        { actions: ["Microsoft.Authorization/roleAssignments/write"], notActions: [] },
      ]),
  };
}

afterEach(() => vi.restoreAllMocks());

describe("Foundry lifecycle preparation", () => {
  it("FP-PREPARE-01/04: lifecycle adapter preserves output mappings and actionable errors", async () => {
    const ctx = context();
    vi.spyOn(foundryPrepareDependencies, "getPermissions").mockResolvedValue([
      { actions: ["*"], notActions: [] },
    ]);
    const driver = new FoundryPrepareDriver();
    const success = await driver.execute(
      cloud,
      ctx,
      new Map([["FOUNDRY_MANAGE_ROLE_ASSIGNMENTS", "CUSTOM_MANAGE_FOUNDRY_RBAC"]])
    );
    expect(success.result._unsafeUnwrap().get("CUSTOM_MANAGE_FOUNDRY_RBAC")).toBe("true");
    const logError = vi.spyOn(ctx.logProvider, "error");
    const invalid = await driver.execute({ ...local, projectEndpoint: "" }, ctx);
    expect(invalid.result._unsafeUnwrapErr().name).toBe("FoundryConfigurationInvalid");
    expect(logError).toHaveBeenCalledOnce();
  });

  it("FP-PREPARE-01: local preparation uses only the CLI identity and performs no permission writes", async () => {
    const deps = dependencies();
    const result = await prepareFoundryProject(local, context(), deps);
    expect(result.isOk()).toBe(true);
    expect(deps.checkLocalIdentity).toHaveBeenCalledOnce();
    expect(deps.getPermissions).not.toHaveBeenCalled();
    expect(result._unsafeUnwrap().get("FOUNDRY_PROJECT_ENDPOINT")).toBe(endpoint);
  });

  it("FP-PREPARE-02: malformed configuration fails before credential use", async () => {
    for (const invalid of [
      { ...local, projectEndpoint: "https://attacker.example/api/projects/test-project" },
      { ...local, projectEndpoint: "http://example.services.ai.azure.com/api/projects/p" },
      { ...local, projectEndpoint: `${endpoint}?api-key=unexpected` },
      { ...local, projectEndpoint: "https://example.services.ai.azure.com/openai/v1" },
      { ...local, modelDeploymentName: " " },
      { ...local, embeddingDeploymentName: "" },
      { ...local, embeddingDeploymentName: 1 },
      { ...cloud, projectResourceId: projectId.replace("/accounts/example/", "/accounts/other/") },
      {
        ...cloud,
        projectResourceId: projectId.replace("/projects/test-project", "/projects/other"),
      },
      { ...cloud, projectResourceId: endpoint },
      { ...cloud, projectResourceId: projectId.replace("/projects/test-project", "") },
      { ...cloud, rbacMode: "silently-skip" },
    ]) {
      const deps = dependencies();
      const result = await prepareFoundryProject(invalid, context(), deps);
      expect(result.isErr()).toBe(true);
      expect(result._unsafeUnwrapErr().name).toBe("FoundryConfigurationInvalid");
      expect(deps.checkLocalIdentity).not.toHaveBeenCalled();
      expect(deps.getPermissions).not.toHaveBeenCalled();
    }
  });

  it("FP-PREPARE-03: CLI authentication failure has an explicit local-user recovery error", async () => {
    const deps = dependencies();
    vi.mocked(deps.checkLocalIdentity).mockRejectedValue(new Error("Azure CLI is not logged in"));
    const result = await prepareFoundryProject(local, context(), deps);
    expect(result._unsafeUnwrapErr().name).toBe("FoundryLocalAuthenticationFailed");
    expect(result._unsafeUnwrapErr().message).toContain("Foundry User");
    expect(result._unsafeUnwrapErr().message).toContain("Foundry resource");
    expect(result._unsafeUnwrapErr().message).toContain("az login");
    expect(result._unsafeUnwrapErr().message).toMatch(/restart local debug.*retry/i);
    expect(deps.getPermissions).not.toHaveBeenCalled();
  });

  it("FP-PREPARE-04: effective wildcard permission enables conditional Bicep assignment", async () => {
    const deps = dependencies();
    vi.mocked(deps.getPermissions).mockResolvedValue([{ actions: ["*"], notActions: [] }]);
    const result = await prepareFoundryProject(cloud, context(), deps);
    expect(result._unsafeUnwrap().get("FOUNDRY_MANAGE_ROLE_ASSIGNMENTS")).toBe("true");
    expect(deps.getPermissions).toHaveBeenCalledWith(projectId, expect.anything());
    expect(deps.checkLocalIdentity).not.toHaveBeenCalled();
  });

  it("FP-CLOUD-01/04: embeddings require account-scoped access and preserve their deployment configuration", async () => {
    const deps = dependencies();
    const result = await prepareFoundryProject(
      { ...cloud, embeddingDeploymentName: "embedding" },
      context(),
      deps
    );
    const accountId = projectId.replace("/projects/test-project", "");
    expect(result.isOk()).toBe(true);
    expect(deps.getPermissions).toHaveBeenCalledWith(accountId, expect.anything());
    expect(result._unsafeUnwrap().get("FOUNDRY_ROLE_ASSIGNMENT_SCOPE")).toBe(accountId);
    expect(result._unsafeUnwrap().get("FOUNDRY_EMBEDDING_DEPLOYMENT_NAME")).toBe("embedding");
  });

  it("FP-PREPARE-05: explicit interactive admin recovery follows missing or inconclusive permission", async () => {
    for (const permissions of [
      [{ actions: ["*"], notActions: ["Microsoft.Authorization/roleAssignments/*"] }],
      undefined,
    ]) {
      const deps = dependencies();
      vi.mocked(deps.getPermissions).mockResolvedValue(permissions);
      const ctx = context(true);
      const select = vi
        .spyOn(ctx.ui!, "selectOption")
        .mockResolvedValue(ok({ type: "success", result: "administrator-managed" }));
      const result = await prepareFoundryProject(cloud, ctx, deps);
      expect(select).toHaveBeenCalledOnce();
      expect(result._unsafeUnwrap().get("FOUNDRY_RBAC_MODE")).toBe("administrator-managed");
      expect(result._unsafeUnwrap().get("FOUNDRY_MANAGE_ROLE_ASSIGNMENTS")).toBe("false");
    }
  });

  it("FP-PREPARE-06: non-interactive missing permission fails instead of changing access mode", async () => {
    const deps = dependencies();
    vi.mocked(deps.getPermissions).mockResolvedValue([]);
    const result = await prepareFoundryProject(cloud, context(), deps);
    expect(result._unsafeUnwrapErr().name).toBe("FoundryRoleAssignmentPermissionRequired");
  });

  it("FP-PREPARE-07: explicit administrator-managed mode does not request IAM permissions", async () => {
    const deps = dependencies();
    const ctx = context();
    const warning = vi.spyOn(ctx.logProvider, "warning");
    const result = await prepareFoundryProject(
      { ...cloud, rbacMode: "administrator-managed" },
      ctx,
      deps
    );
    expect(result._unsafeUnwrap().get("FOUNDRY_MANAGE_ROLE_ASSIGNMENTS")).toBe("false");
    expect(deps.getPermissions).not.toHaveBeenCalled();
    expect(warning).toHaveBeenCalled();
  });

  it("FP-PREPARE-08: permission-recovery cancellation is preserved", async () => {
    const deps = dependencies();
    vi.mocked(deps.getPermissions).mockResolvedValue([]);
    const ctx = context(true);
    const cancellation = new UserCancelError();
    vi.spyOn(ctx.ui!, "selectOption").mockResolvedValue(err(cancellation));
    const result = await prepareFoundryProject(cloud, ctx, deps);
    expect(result._unsafeUnwrapErr()).toBe(cancellation);
  });

  it.each(["cancel", { id: "cancel", label: "Cancel" }])(
    "FP-PREPARE-08: choosing Cancel never becomes administrator-managed success",
    async (selection) => {
      const deps = dependencies();
      vi.mocked(deps.getPermissions).mockResolvedValue([]);
      const ctx = context(true);
      vi.spyOn(ctx.ui!, "selectOption").mockResolvedValue(
        ok({ type: "success", result: selection })
      );
      const result = await prepareFoundryProject(cloud, ctx, deps);
      expect(result._unsafeUnwrapErr()).toBeInstanceOf(UserCancelError);
    }
  );

  it("FP-PREPARE-09: permission service failures never become successful automatic authorization", async () => {
    const deps = dependencies();
    const failure = new Error("Permission service unavailable");
    vi.mocked(deps.getPermissions).mockRejectedValue(failure);
    const result = await prepareFoundryProject(cloud, context(), deps);
    expect(result._unsafeUnwrapErr().name).toBe("FoundryPermissionCheckFailed");
    expect(result._unsafeUnwrapErr().innerError).toBe(failure);
  });

  it("FP-PREPARE-10: persisted administrator mode is stable across reruns and flag changes", async () => {
    const deps = dependencies();
    vi.stubEnv("TEAMSFX_FOUNDRY_PROJECT_ENABLED", "false");
    for (let attempt = 0; attempt < 2; attempt++) {
      const result = await prepareFoundryProject(
        { ...cloud, rbacMode: "administrator-managed" },
        context(),
        deps
      );
      expect(result._unsafeUnwrap().get("FOUNDRY_RBAC_MODE")).toBe("administrator-managed");
    }
    expect(deps.getPermissions).not.toHaveBeenCalled();
    vi.unstubAllEnvs();
  });

  it("FP-PREPARE-11: preparation outputs and logs contain configuration but no credentials", async () => {
    const deps = dependencies();
    const ctx = context();
    const info = vi.spyOn(ctx.logProvider, "info");
    const warning = vi.spyOn(ctx.logProvider, "warning");
    const result = await prepareFoundryProject(cloud, ctx, deps);
    expect(result.isOk()).toBe(true);
    const keys = [...result._unsafeUnwrap().keys()];
    expect(keys.some((key) => /TOKEN|SECRET|API_KEY/.test(key))).toBe(false);
    expect(JSON.stringify([...info.mock.calls, ...warning.mock.calls])).not.toContain("fakeToken");
  });
});
