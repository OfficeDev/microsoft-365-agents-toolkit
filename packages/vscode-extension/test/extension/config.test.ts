// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { err, LogLevel, ok, UserError } from "@microsoft/teamsfx-api";
import * as vscode from "vscode";
import VsCodeLogInstance from "../../src/commonlib/log";
import { ConfigManager, configMgr } from "../../src/config";
import { ExtTelemetry } from "../../src/telemetry/extTelemetry";
import * as vsc_ui from "../../src/qm/vsc_ui";
import * as lifecycleHandlers from "../../src/handlers/lifecycleHandlers";
import { vi, assert, expect } from "vitest";
import { ConfigurationKey } from "../../src/constants";
import { localize } from "../../src/utils/localizeUtils";
import extensionManifest from "../../package.json";

describe("configMgr", () => {
  it.each([true, false])(
    "AC-02: keeps the active broker configuration until reload (initially %s)",
    (initiallyEnabled) => {
      const manager = new ConfigManager();
      const setting = vi.spyOn(manager, "getConfiguration").mockReturnValue(initiallyEnabled);
      vi.spyOn(manager, "loadLogLevel").mockReturnValue();
      vi.spyOn(manager, "loadFeatureFlags").mockReturnValue();
      vi.spyOn(ExtTelemetry, "sendTelemetryEvent").mockReturnValue();
      manager.loadConfigs();
      setting.mockReturnValue(!initiallyEnabled);
      manager.loadConfigs();
      expect(manager.getBrokerAuthEnabled()).toBe(initiallyEnabled);
    }
  );

  describe("loadLogLevel", () => {
    afterEach(async () => {
      vi.restoreAllMocks();
    });
    it("Debug", () => {
      vi.spyOn(vscode.workspace, "getConfiguration").mockReturnValue({
        get: () => {
          return "Debug";
        },
      } as any);
      configMgr.loadLogLevel();
      assert.equal(VsCodeLogInstance.logLevel, LogLevel.Debug);
    });

    it("Verbose", () => {
      vi.spyOn(vscode.workspace, "getConfiguration").mockReturnValue({
        get: () => {
          return "Verbose";
        },
      } as any);
      configMgr.loadLogLevel();
      assert.equal(VsCodeLogInstance.logLevel, LogLevel.Verbose);
    });

    it("Info", () => {
      vi.spyOn(vscode.workspace, "getConfiguration").mockReturnValue({
        get: () => {
          return "Info";
        },
      } as any);
      configMgr.loadLogLevel();
      assert.equal(VsCodeLogInstance.logLevel, LogLevel.Info);
    });
  });

  describe("changeConfigCallback", () => {
    it("AC-01: registers a default-off user-level broker setting without the window proposal", () => {
      expect(extensionManifest.contributes.configuration.properties).toHaveProperty(
        "M365AgentsToolkit.enableBrokerAuth",
        expect.objectContaining({ type: "boolean", default: false, scope: "application" })
      );
      expect(extensionManifest.enabledApiProposals).not.toContain("nativeWindowHandle");
    });

    it.each([true, false])(
      "AC-02: reloads only when the user accepts the broker-setting prompt (%s)",
      async (accept) => {
        vi.spyOn(configMgr, "loadConfigs").mockReturnValue();
        const prompt = vi
          .spyOn(vscode.window, "showInformationMessage")
          .mockResolvedValue(accept ? localize("teamstoolkit.brokerAuth.reloadWindow") : undefined);
        const execute = vi.spyOn(vscode.commands, "executeCommand").mockResolvedValue(undefined);

        await configMgr.changeConfigCallback({
          affectsConfiguration: (key) => key === "M365AgentsToolkit.enableBrokerAuth",
        });

        expect(prompt).toHaveBeenCalledOnce();
        if (accept) {
          expect(execute).toHaveBeenCalledWith("workbench.action.reloadWindow");
        } else {
          expect(execute).not.toHaveBeenCalled();
        }
      }
    );

    it("happy", () => {
      const stub = vi.spyOn(configMgr, "loadConfigs").mockReturnValue();
      configMgr.changeConfigCallback({ affectsConfiguration: () => true });
      assert.isTrue(stub.called);
    });
  });
  describe("loadConfigs", () => {
    beforeEach(async () => {
      vi.spyOn(ExtTelemetry, "sendTelemetryEvent");
      vi.spyOn(vscode.workspace, "getConfiguration").mockReturnValue({
        get: () => {
          return "test";
        },
      } as any);
    });
    it("happy", () => {
      const stub = vi.spyOn(configMgr, "loadLogLevel").mockReturnValue();
      const stub2 = vi.spyOn(configMgr, "loadFeatureFlags").mockReturnValue();
      configMgr.loadConfigs();
      assert.isTrue(stub.called);
      assert.isTrue(stub2.called);
    });
  });

  describe("loadFeatureFlags", () => {
    afterEach(() => {
      delete process.env.ATK_FRONTIER;
      vi.restoreAllMocks();
    });

    it("happy", () => {
      const stub = vi.spyOn(configMgr, "getConfiguration").mockReturnValue(false);
      configMgr.loadFeatureFlags();
      assert.isTrue(stub.called);
    });

    it.each([true, false])(
      "loads ATK_FRONTIER=%s from the enableFrontier user setting",
      (enabled) => {
        const getConfigurationStub = vi
          .spyOn(configMgr, "getConfiguration")
          .mockImplementation((key) => key === ConfigurationKey.EnableFrontier && enabled);

        configMgr.loadFeatureFlags();

        assert.isTrue(getConfigurationStub.calledWith(ConfigurationKey.EnableFrontier, false));
        assert.equal(process.env.ATK_FRONTIER, enabled.toString());
      }
    );
  });

  describe("registerConfigChangeCallback", () => {
    it("happy", () => {
      const stub = vi.spyOn(configMgr, "loadConfigs").mockReturnValue();
      configMgr.registerConfigChangeCallback();
      assert.isTrue(stub.called);
    });
  });
});
