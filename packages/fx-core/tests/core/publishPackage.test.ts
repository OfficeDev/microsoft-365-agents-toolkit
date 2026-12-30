// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { AppManifestUtils, err, ok } from "@microsoft/teamsfx-api";
import axios, { AxiosError, InternalAxiosRequestConfig } from "axios";
import FormData from "form-data";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { MosServiceScope } from "../../src/common/constants";
import { FeatureFlags, featureFlagManager } from "../../src/common/featureFlags";
import * as utils from "../../src/common/utils";
import * as certs from "../../src/component/driver/teamsApp/utils/McpCertVerification";
import { envUtil } from "../../src/component/utils/envUtil";
import { FxCore } from "../../src/core/FxCore";
import { FxCoreClient, IFxCoreClient } from "../../src/core/FxCoreClient";
import { UserCancelError } from "../../src/error";
import {
  AppPackageOverrides,
  createAppPackage as createFixturePackage,
} from "../component/driver/deploy/spfx/preparedPublicationFixtures";
import { MockTools } from "./utils";

function createAppPackage(version = "2.3.4", overrides: AppPackageOverrides = {}): Buffer {
  return createFixturePackage(version, {
    ...overrides,
    agent: { actions: undefined, ...overrides.agent },
  });
}

describe("FxCoreClient.publishPackage", () => {
  const originalAdapter = axios.defaults.adapter;
  const originalRai = process.env.TEAMSFX_RAI_VALIDATION_ENABLED;
  let directory: string;
  let packageFile: string;
  let tools: MockTools;
  let requests: InternalAxiosRequestConfig[];
  let onRequest: (config: InternalAxiosRequestConfig) => unknown | Promise<unknown>;
  let pending: ReturnType<typeof vi.fn>;

  beforeEach(async () => {
    directory = await mkdtemp(join(tmpdir(), "atk-publish-package-"));
    packageFile = join(directory, "app.zip");
    await writeFile(packageFile, createAppPackage());
    tools = new MockTools();
    vi.spyOn(tools.ui, "confirm");
    vi.spyOn(tools.tokenProvider.m365TokenProvider, "getAccessToken");
    requests = [];
    pending = vi.fn();
    process.env.TEAMSFX_RAI_VALIDATION_ENABLED = "false";
    onRequest = (config) => {
      if (config.url === "/config/v1/environment") {
        return { titlesServiceUrl: "https://titles.example.test" };
      }
      if (config.method === "post" && config.url === "/builder/v1/users/packages") {
        return { statusId: "status-123" };
      }
      if (config.url === "/builder/v1/users/packages/status/status-123") {
        return { titleId: "confirmed-title", appId: "confirmed-app" };
      }
      throw new Error(`Unexpected HTTP request: ${config.method} ${config.url}`);
    };
    axios.defaults.adapter = async (config) => {
      requests.push(config);
      const data = await onRequest(config);
      return {
        data,
        status: pending() ? 202 : 200,
        statusText: "OK",
        headers: {},
        config,
        request: { method: config.method?.toUpperCase() },
      };
    };
  });

  afterEach(async () => {
    axios.defaults.adapter = originalAdapter;
    if (originalRai === undefined) delete process.env.TEAMSFX_RAI_VALIDATION_ENABLED;
    else process.env.TEAMSFX_RAI_VALIDATION_ENABLED = originalRai;
    vi.useRealTimers();
    vi.restoreAllMocks();
    await rm(directory, { recursive: true, force: true });
  });

  function publish(signal?: AbortSignal) {
    const client: IFxCoreClient = new FxCoreClient(tools);
    return client.publishPackage({ packageFile }, { signal });
  }

  it.each([false, true])(
    "PUB-PKG-08: respects the engine boundary (pre-aborted=%s)",
    async (preAborted) => {
      expect(FxCore.prototype).toHaveProperty("publishPackage");
      const enginePublish = vi.spyOn(FxCore.prototype, "publishPackage");
      const controller = new AbortController();
      if (preAborted) controller.abort();
      const inputs = Object.freeze({ packageFile });
      const options = Object.freeze({ signal: controller.signal });
      const result = await new FxCoreClient(tools).publishPackage(inputs, options);

      if (preAborted) {
        expect(result.isErr() && result.error.name).toBe("UserCancel");
        expect(enginePublish).not.toHaveBeenCalled();
        expect(requests).toEqual([]);
      } else {
        expect(enginePublish).toHaveBeenCalledExactlyOnceWith({
          packageFile,
          abortSignal: controller.signal,
        });
        expect(result.isOk() && result.value).toEqual({
          titleId: "confirmed-title",
          appId: "confirmed-app",
        });
        expect(requests).toHaveLength(3);
      }
    }
  );

  it.each([true, false])(
    "PUB-PKG-01: submits a valid package (DA=%s) through MOS Tenant only, without project state",
    async (declarative) => {
      if (!declarative) {
        await writeFile(
          packageFile,
          createAppPackage("2.3.4", {
            manifest: {
              copilotAgents: undefined,
              staticTabs: [
                {
                  entityId: "home",
                  name: "Home",
                  contentUrl: "https://example.test",
                  scopes: ["personal"],
                },
              ],
            },
          })
        );
      }
      const projectPublish = vi.spyOn(FxCore.prototype, "publishApplication");
      const graphPublish = vi.spyOn(FxCore.prototype, "publishTeamsAppCLIV3");
      const packageBuild = vi.spyOn(FxCore.prototype, "packageTeamsAppCLIV3");
      const readEnv = vi.spyOn(envUtil, "readEnv");
      const result = await publish();
      expect(result.isOk() && result.value).toEqual({
        titleId: "confirmed-title",
        appId: "confirmed-app",
      });
      expect(tools.ui.confirm).not.toHaveBeenCalled();
      expect(tools.tokenProvider.m365TokenProvider.getAccessToken).toHaveBeenCalledExactlyOnceWith({
        scopes: MosServiceScope(),
      });
      expect(requests.map((request) => request.url)).toEqual([
        "/config/v1/environment",
        "/builder/v1/users/packages",
        "/builder/v1/users/packages/status/status-123",
      ]);
      expect(requests[1].baseURL).toBe("https://titles.example.test");
      expect(requests[1].params).toEqual({ scope: "Tenant" });
      expect(requests[1].headers.Authorization).toBe("Bearer fakeToken");
      for (const spy of [projectPublish, graphPublish, packageBuild, readEnv]) {
        expect(spy).not.toHaveBeenCalled();
      }
    }
  );

  it.each(["missing", "oversize"])("PUB-PKG-02: rejects %s without upload", async (invalid) => {
    if (invalid === "missing") await rm(packageFile);
    if (invalid === "oversize") await writeFile(packageFile, Buffer.alloc(10 * 1024 * 1024 + 1));
    const result = await publish();
    expect(result.isErr()).toBe(true);
    expect(tools.ui.confirm).not.toHaveBeenCalled();
    expect(requests).toEqual([]);
  });

  it("PUB-PKG-03: leaves package content acceptance to MOS without schema or certificate checks", async () => {
    await writeFile(
      packageFile,
      createAppPackage("2.3.4", {
        manifest: { $schema: "http://untrusted.invalid/schema" },
        agent: { actions: [{ id: "action", file: "plugin.json" }] },
        files: { "plugin.json": "invalid JSON: supplied package contents belong to MOS" },
      })
    );
    const fetch = vi.spyOn(AppManifestUtils, "fetchSchema");
    const certificates = vi.spyOn(certs, "verifyLocalMCPPluginCerts");
    expect((await publish()).isOk()).toBe(true);
    expect(fetch).not.toHaveBeenCalled();
    expect(certificates).not.toHaveBeenCalled();
    expect(requests).toHaveLength(3);
  });

  it.each(["missing", "declining"])(
    "PUB-PKG-03: submits without confirmation even when UI is %s",
    async (ui) => {
      if (ui === "missing") tools.ui.confirm = undefined;
      else vi.mocked(tools.ui.confirm).mockResolvedValue(ok({ type: "success", result: false }));
      const result = await publish();
      expect(result.isOk()).toBe(true);
      if (tools.ui.confirm) expect(tools.ui.confirm).not.toHaveBeenCalled();
      expect(requests).toHaveLength(3);
    }
  );

  it("PUB-PKG-03: preserves supplied token errors", async () => {
    const failure = new UserCancelError("supplied");
    vi.mocked(tools.tokenProvider.m365TokenProvider.getAccessToken).mockResolvedValue(err(failure));
    const result = await publish();
    expect(result.isErr() && result.error).toBe(failure);
    expect(requests).toEqual([]);
  });

  it.each(["discovery", "upload", "status", "missing-status", "missing-ids", "rai-failure"])(
    "PUB-PKG-04: handles %s without retrying a mutation or using a fallback",
    async (failure) => {
      const handler = onRequest;
      onRequest = async (config) => {
        if (
          (failure === "discovery" && config.url?.includes("/config/")) ||
          (failure === "upload" && config.method === "post") ||
          (failure === "status" && config.url?.includes("/status/"))
        ) {
          // A response-shaped service error and an uncertain transport failure
          // both must prevent a second package POST.
          throw new AxiosError(
            "service failed",
            failure === "upload" ? "ECONNRESET" : "ERR_BAD_REQUEST",
            config,
            undefined,
            failure === "upload"
              ? undefined
              : {
                  status: 400,
                  statusText: "Bad Request",
                  data: { error: { message: "rejected" } },
                  headers: {},
                  config,
                }
          );
        }
        if (failure === "missing-status" && config.method === "post") return {};
        if (failure === "missing-ids" && config.url?.includes("/status/"))
          return { titleId: "only-title" };
        if (failure === "rai-failure" && config.url?.includes("/status/")) {
          return { validationInfo: { status: "failed", failureReasons: [] } };
        }
        return handler(config);
      };
      if (failure === "rai-failure") process.env.TEAMSFX_RAI_VALIDATION_ENABLED = "true";
      const result = await publish();
      expect(result.isErr()).toBe(true);
      expect(requests.filter((request) => request.method === "post")).toHaveLength(
        failure === "discovery" ? 0 : 1
      );
    }
  );

  it.each(["before", "token", "discovery", "upload", "status"])(
    "PUB-PKG-05: cancellation at %s stops subsequent calls and upload retries",
    async (stage) => {
      const controller = new AbortController();
      if (stage === "before") controller.abort();
      if (stage === "token")
        vi.mocked(tools.tokenProvider.m365TokenProvider.getAccessToken).mockImplementation(
          async () => {
            controller.abort();
            return ok("fakeToken");
          }
        );
      const handler = onRequest;
      onRequest = async (config) => {
        if (
          (stage === "discovery" && config.url?.includes("/config/")) ||
          (stage === "upload" && config.method === "post") ||
          (stage === "status" && config.url?.includes("/status/"))
        ) {
          expect(config.signal).toBe(controller.signal);
          controller.abort();
        }
        return handler(config);
      };
      const result = await publish(controller.signal);
      expect(result.isErr() && result.error.name).toBe("UserCancel");
      expect(requests).toHaveLength(
        { before: 0, token: 0, discovery: 1, upload: 2, status: 3 }[stage]
      );
    }
  );

  it("PUB-PKG-05: aborts a pending polling wait without another HTTP call", async () => {
    const controller = new AbortController();
    const handler = onRequest;
    let pollReached!: () => void;
    const reached = new Promise<void>((resolve) => {
      pollReached = resolve;
    });
    onRequest = async (config) => {
      if (config.url?.includes("/status/")) {
        pending.mockReturnValue(true);
        pollReached();
        return {};
      }
      return handler(config);
    };
    const operation = publish(controller.signal);
    await reached;
    // Let the response settle and the polling delay begin.
    await new Promise<void>((resolve) => setImmediate(resolve));
    controller.abort();
    const result = await operation;
    expect(result.isErr() && result.error.name).toBe("UserCancel");
    expect(requests).toHaveLength(3);
  });

  it.each(["discovery", "upload", "status"])(
    "PUB-PKG-05: interrupts an in-flight %s HTTP request through the supplied signal",
    async (stage) => {
      const controller = new AbortController();
      const handler = onRequest;
      let requestStarted!: () => void;
      const started = new Promise<void>((resolve) => {
        requestStarted = resolve;
      });
      onRequest = (config) => {
        if (
          (stage === "discovery" && config.url?.includes("/config/")) ||
          (stage === "upload" && config.method === "post") ||
          (stage === "status" && config.url?.includes("/status/"))
        ) {
          expect(config.signal).toBe(controller.signal);
          requestStarted();
          return new Promise((_, reject) => {
            config.signal?.addEventListener?.(
              "abort",
              () => reject(new AxiosError("cancelled", "ERR_CANCELED", config)),
              { once: true }
            );
          });
        }
        return handler(config);
      };
      const operation = publish(controller.signal);
      await started;
      controller.abort();
      const result = await operation;
      expect(result.isErr() && result.error.name).toBe("UserCancel");
      expect(requests).toHaveLength({ discovery: 1, upload: 2, status: 3 }[stage]);
    }
  );

  it("PUB-PKG-04: waits for successful RAI validation and returns confirmed IDs", async () => {
    process.env.TEAMSFX_RAI_VALIDATION_ENABLED = "true";
    const wait = vi.spyOn(utils, "waitSeconds").mockResolvedValue(undefined);
    const handler = onRequest;
    let polls = 0;
    onRequest = (config) => {
      if (config.url?.includes("/status/")) {
        polls++;
        if (polls === 1) {
          pending.mockReturnValue(true);
          return { validationInfo: { status: "pending" } };
        }
        pending.mockReturnValue(false);
        return {
          titleId: "rai-title",
          appId: "rai-app",
          validationInfo: { status: "successful" },
        };
      }
      return handler(config);
    };
    const result = await publish();
    expect(result.isOk() && result.value).toEqual({ titleId: "rai-title", appId: "rai-app" });
    expect(wait).toHaveBeenCalledExactlyOnceWith(7);
    expect(requests.filter((request) => request.method === "post")).toHaveLength(1);
    expect(requests[1].params).toEqual({ scope: "Tenant", isRAIValidationAsync: true });
    expect(requests[2].params).toEqual({ isRAIValidationAsync: true });
  });

  it("PUB-PKG-06: uploads the original bytes even with incremental skills enabled and a replaced source", async () => {
    const original = createAppPackage("2.3.4", {
      agent: { version: "v1.9", agent_skills: [{ folder: "skills/weather" }] },
      files: {
        "skills/weather/SKILL.md": "---\nname: weather\ndescription: Weather\n---\nInstructions",
      },
    });
    await writeFile(packageFile, original);
    vi.spyOn(featureFlagManager, "getBooleanValue").mockImplementation(
      (flag) => flag === FeatureFlags.IncrementalSkillUpload
    );
    vi.mocked(tools.tokenProvider.m365TokenProvider.getAccessToken).mockImplementation(async () => {
      await writeFile(packageFile, Buffer.from("replaced during authentication"));
      return ok("fakeToken");
    });
    expect((await publish()).isOk()).toBe(true);
    const body = requests[1].data;
    expect(body).toBeInstanceOf(FormData);
    if (!(body instanceof FormData)) throw new Error("Missing multipart body");
    expect(body.getBuffer().includes(original)).toBe(true);
    expect(requests).toHaveLength(3);
    expect(await readFile(packageFile, "utf8")).toBe("replaced during authentication");
  });
});
