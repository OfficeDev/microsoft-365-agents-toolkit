// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { vi, expect } from "vitest";
import { LogLevel, type Configuration } from "@azure/msal-node";

const mocks = vi.hoisted(() => ({
  configs: [] as Configuration[],
  brokerAvailable: true,
  createBroker: vi.fn(),
}));

vi.mock("@azure/msal-node-extensions", async (importOriginal) => ({
  ...(await importOriginal<typeof import("@azure/msal-node-extensions")>()),
  NativeBrokerPlugin: class {
    isBrokerAvailable = mocks.brokerAvailable;
    constructor() {
      mocks.createBroker();
    }
  },
}));

vi.mock("../../src/commonlib/codeFlowLogin", async (importOriginal) => ({
  ...(await importOriginal<typeof import("../../src/commonlib/codeFlowLogin")>()),
  CodeFlowLogin: class {
    constructor(_scopes: string[], config: Configuration) {
      mocks.configs.push(config);
    }
  },
}));

describe("M365 broker configuration", () => {
  beforeEach(() => {
    mocks.configs.length = 0;
    mocks.brokerAvailable = true;
    mocks.createBroker.mockClear();
    vi.stubEnv("CODESPACES", "");
    vi.stubEnv("TEAMSFX_BROKER_AUTH", "true");
  });

  afterEach(() => {
    vi.unstubAllEnvs();
    vi.unstubAllGlobals();
  });

  it("AC-05: does not attribute shared native diagnostics to ATK authentication failures", async () => {
    vi.resetModules();
    const { configMgr } = await import("../../src/config");
    const { default: log } = await import("../../src/commonlib/log");
    vi.spyOn(configMgr, "getConfiguration").mockReturnValue(true);
    vi.stubGlobal("process", Object.create(process, { platform: { value: "win32" } }));
    const debug = vi.spyOn(log, "debug").mockReturnValue();
    const error = vi.spyOn(log, "error").mockReturnValue();
    const { M365Login } = await import("../../src/commonlib/m365Login");
    M365Login.getInstance();
    const logger = mocks.configs[0].system?.loggerOptions?.loggerCallback;
    expect(logger).toBeTypeOf("function");

    const privateMessage = "PII diagnostic";
    logger?.(LogLevel.Error, privateMessage, true);
    expect(debug).not.toHaveBeenCalledWith(privateMessage);
    expect(error).not.toHaveBeenCalledWith(privateMessage);

    for (const code of [3399548929, 3399549144]) {
      const message = `StatusInternal::InteractionRequired, InternalEvent::None, Error Code ${code}, Context 'Interaction is required.'`;
      logger?.(LogLevel.Error, message, false);
      expect(debug).toHaveBeenCalledWith(message);
    }
    expect(error).not.toHaveBeenCalled();

    for (const message of [
      "StatusInternal::IncorrectConfiguration, Error Code 3399614466, AADSTS90002: Tenant not found.",
      "StatusInternal::InteractionRequired, InternalEvent::None, Error Code 3399614467, AADSTS9002313: Invalid request.",
      "Unexpected MSAL failure",
    ]) {
      logger?.(LogLevel.Error, message, false);
      expect(debug).toHaveBeenCalledWith(message);
    }
    expect(error).not.toHaveBeenCalled();
  });

  it.each([
    { enabled: false, platform: "win32", codespaces: "", available: true, expected: false },
    { enabled: true, platform: "win32", codespaces: "", available: true, expected: true },
    { enabled: true, platform: "darwin", codespaces: "", available: true, expected: false },
    { enabled: true, platform: "linux", codespaces: "", available: true, expected: false },
    { enabled: true, platform: "win32", codespaces: "true", available: true, expected: false },
    { enabled: true, platform: "win32", codespaces: "", available: false, expected: false },
  ])(
    "AC-05: configures broker only for enabled supported hosts: $enabled/$platform/$codespaces/$available",
    async ({ enabled, platform, codespaces, available, expected }) => {
      vi.resetModules();
      const { configMgr: freshConfigMgr } = await import("../../src/config");
      const { default: log } = await import("../../src/commonlib/log");
      const warning = vi.spyOn(log, "warning").mockReturnValue();
      vi.spyOn(freshConfigMgr, "getConfiguration").mockReturnValue(enabled);
      vi.stubGlobal("process", Object.create(process, { platform: { value: platform } }));
      vi.stubEnv("CODESPACES", codespaces);
      mocks.brokerAvailable = available;
      const { M365Login } = await import("../../src/commonlib/m365Login");

      M365Login.getInstance();

      expect(mocks.configs[0].broker?.nativeBrokerPlugin?.isBrokerAvailable ?? false).toBe(
        expected
      );
      expect(mocks.createBroker).toHaveBeenCalledTimes(
        enabled && platform === "win32" && !codespaces ? 1 : 0
      );
      if (enabled && !expected) {
        expect(warning).toHaveBeenCalled();
      }
      if (!enabled) {
        const error = vi.spyOn(log, "error").mockReturnValue();
        const message =
          "StatusInternal::InteractionRequired, InternalEvent::None, Error Code 3399549144,";
        mocks.configs[0].system?.loggerOptions?.loggerCallback?.(LogLevel.Error, message, false);
        expect(error).toHaveBeenCalledWith(message);
      }
    }
  );
});
