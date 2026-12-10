// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { Platform } from "@microsoft/teamsfx-api";
import axios, { AxiosError, AxiosHeaders, AxiosResponse } from "axios";
import { afterEach, describe, expect, it, vi } from "vitest";
import { foundryPrepareDependencies } from "../../src/component/driver/foundry/prepare";
import { DriverContext } from "../../src/component/driver/interface/commonArgs";
import { MockedAzureAccountProvider, MockedM365Provider, MockLogProvider } from "../core/utils";

const scope =
  "/subscriptions/00000000-0000-0000-0000-000000000001/resourceGroups/foundry-rg/providers/Microsoft.CognitiveServices/accounts/example/projects/test-project";
const permissionsUrl = `https://management.azure.com${scope}/providers/Microsoft.Authorization/permissions`;
const ctx: DriverContext = {
  azureAccountProvider: new MockedAzureAccountProvider(),
  m365TokenProvider: new MockedM365Provider(),
  logProvider: new MockLogProvider(),
  progressBar: undefined,
  ui: undefined,
  projectPath: process.cwd(),
  platform: Platform.VSCode,
  nonInteractive: true,
};

function response(data: unknown, status = 200): AxiosResponse<unknown> {
  return {
    data,
    status,
    statusText: String(status),
    config: { headers: new AxiosHeaders() },
    headers: new AxiosHeaders(),
  };
}

afterEach(() => vi.restoreAllMocks());

describe("Foundry role permission transport", () => {
  it("FP-PREPARE-04: checks effective permissions with provisioning identity and safe pagination", async () => {
    const request = vi
      .spyOn(axios, "get")
      .mockResolvedValueOnce(
        response({
          value: [{ actions: ["Microsoft.Resources/*"], notActions: [] }],
          nextLink: `${permissionsUrl}?api-version=2022-04-01&$skiptoken=next`,
        })
      )
      .mockResolvedValueOnce(
        response({
          value: [{ actions: ["Microsoft.Authorization/roleAssignments/write"], notActions: [] }],
        })
      );
    const permissions = await foundryPrepareDependencies.getPermissions(scope, ctx);
    expect(permissions).toHaveLength(2);
    expect(request).toHaveBeenCalledTimes(2);
    expect(request.mock.calls[0][0]).toBe(`${permissionsUrl}?api-version=2022-04-01`);
    expect(request.mock.calls[0][1]?.maxRedirects).toBe(0);
    expect(request.mock.calls[0][1]?.headers).toHaveProperty("Authorization");
  });

  it("FP-PREPARE-09: forbidden permission enumeration remains inconclusive, not authorized", async () => {
    vi.spyOn(axios, "get").mockRejectedValue(
      new AxiosError("Forbidden", "ERR_BAD_REQUEST", undefined, undefined, response({}, 403))
    );
    expect(await foundryPrepareDependencies.getPermissions(scope, ctx)).toBeUndefined();
  });

  it("FP-PREPARE-09: untrusted pagination never receives the provisioning token", async () => {
    const request = vi.spyOn(axios, "get").mockResolvedValueOnce(
      response({
        value: [{ actions: ["*"], notActions: [] }],
        nextLink: "https://attacker.example/permissions",
      })
    );
    await expect(foundryPrepareDependencies.getPermissions(scope, ctx)).rejects.toThrow(
      "Invalid permissions pagination response"
    );
    expect(request).toHaveBeenCalledOnce();
  });
});
