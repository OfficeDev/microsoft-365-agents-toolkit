// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { vi } from "vitest";

const expressMocks = vi.hoisted(() => ({
  app: {
    listen: vi.fn(() => ({
      address: vi.fn(() => ({ port: 12345 })),
      close: vi.fn(),
      on: vi.fn(),
    })),
    post: vi.fn(),
    use: vi.fn(),
  },
  urlencoded: vi.fn(() => vi.fn()),
}));

vi.mock("express", () => ({
  default: Object.assign(
    vi.fn(() => expressMocks.app),
    {
      urlencoded: expressMocks.urlencoded,
    }
  ),
}));

vi.mock("../../src/commonlib/cacheAccess", async (importOriginal) => ({
  ...(await importOriginal<typeof import("../../src/commonlib/cacheAccess")>()),
  saveAccountId: vi.fn(),
}));

import { CodeFlowLogin } from "../../src/commonlib/codeFlowLogin";
import * as vscode from "vscode";
import VsCodeLogInstance from "../../src/commonlib/log";
import { localize } from "../../src/utils/localizeUtils";
import type { AuthenticationResult } from "@azure/msal-node";

describe("M365 broker sign-in", () => {
  function tokenResult(accessToken: string): AuthenticationResult {
    return {
      authority: "",
      uniqueId: "",
      tenantId: "",
      scopes: ["scope"],
      account: {
        homeAccountId: "broker-account",
        localAccountId: "broker-account",
        environment: "",
        tenantId: "",
        username: "",
      },
      idToken: "",
      idTokenClaims: {},
      accessToken,
      fromCache: false,
      expiresOn: null,
      tokenType: "Bearer",
      correlationId: "",
    };
  }

  function createLogin() {
    const login = new CodeFlowLogin([], { auth: { clientId: "fake-client-id" } }, 0, "appStudio");
    vi.spyOn(login, "loginWithBrowser").mockResolvedValue("browser-token");
    return login;
  }

  beforeEach(() => {
    expressMocks.app.post.mockClear();
    vi.stubEnv("CODESPACES", "");
    vi.spyOn(VsCodeLogInstance, "info").mockReturnValue();
    vi.spyOn(VsCodeLogInstance, "warning").mockReturnValue();
    vi.spyOn(vscode.window, "showInformationMessage").mockResolvedValue(undefined);
  });

  afterEach(() => {
    expressMocks.app.post.mockClear();
    vi.unstubAllEnvs();
  });

  it("AC-03: signs in with an available broker without accessing the proposed window API", async () => {
    const login = createLogin();
    login.isBrokerAvailable = true;
    const nativeHandle = vi.fn(() => {
      throw new Error("Proposed API is unavailable in stable VS Code");
    });
    Object.defineProperty(vscode.window, "nativeHandle", {
      configurable: true,
      get: nativeHandle,
    });
    const acquire = vi
      .spyOn(login.pca, "acquireTokenInteractive")
      .mockResolvedValue(tokenResult("broker-token"));
    try {
      expect(await login.login(["scope"], "user@example.test", "tenant")).toBe("broker-token");
      expect(nativeHandle).not.toHaveBeenCalled();
      expect(acquire).toHaveBeenCalledWith(
        expect.objectContaining({ scopes: ["scope"], loginHint: "user@example.test" })
      );
      expect(acquire.mock.calls[0][0]).not.toHaveProperty("windowHandle");
    } finally {
      Reflect.deleteProperty(vscode.window, "nativeHandle");
    }
  });

  it("AC-04: starts WAM without waiting for the window hint to be dismissed", async () => {
    const login = createLogin();
    login.isBrokerAvailable = true;
    const prompt = vi
      .spyOn(vscode.window, "showInformationMessage")
      .mockImplementation(() => new Promise(() => {}));
    const acquire = vi.spyOn(login.pca, "acquireTokenInteractive").mockImplementation(async () => {
      expect(prompt).toHaveBeenCalledWith(localize("teamstoolkit.brokerAuth.windowHint"));
      expect(VsCodeLogInstance.info).toHaveBeenCalledWith(
        localize("teamstoolkit.brokerAuth.windowHint")
      );
      return tokenResult("broker-token");
    });
    expect(await login.login(["scope"])).toBe("broker-token");
    expect(acquire).toHaveBeenCalledOnce();
  });

  it("AC-04: does not show a broker-window hint for silent authentication", async () => {
    const login = createLogin();
    login.isBrokerAvailable = true;
    login.account = tokenResult("silent-token").account;
    vi.spyOn(login.pca, "acquireTokenSilent").mockResolvedValue(tokenResult("silent-token"));
    expect((await login.getToken(["scope"])).isOk()).toBe(true);
    expect(vscode.window.showInformationMessage).not.toHaveBeenCalled();
  });

  it("AC-05: correlates successful silent broker requests without logging tokens or account identifiers", async () => {
    const login = createLogin();
    login.isBrokerAvailable = true;
    login.account = tokenResult("sensitive-access-token").account;
    const debug = vi.spyOn(VsCodeLogInstance, "debug").mockReturnValue();
    const acquire = vi
      .spyOn(login.pca, "acquireTokenSilent")
      .mockResolvedValue(tokenResult("sensitive-access-token"));

    expect((await login.getToken(["scope"])).isOk()).toBe(true);

    const correlationId = acquire.mock.calls[0][0].correlationId;
    expect(correlationId).toEqual(expect.any(String));
    expect(debug).toHaveBeenCalledWith(
      expect.stringContaining(`[Broker auth] Silent request ${correlationId} started`)
    );
    expect(debug).toHaveBeenCalledWith(
      `[Broker auth] Silent request ${correlationId} completed; tokenReturned=true`
    );
    const diagnostics = debug.mock.calls.flat().join("\n");
    expect(diagnostics).not.toContain("sensitive-access-token");
    expect(diagnostics).not.toContain("broker-account");
  });

  it("AC-05: ignores the old environment opt-in when no broker is configured", async () => {
    vi.stubEnv("TEAMSFX_BROKER_AUTH", "true");
    const login = createLogin();
    const browser = vi.spyOn(login, "loginWithBrowser").mockResolvedValue("browser-token");
    expect(await login.login(["scope"])).toBe("browser-token");
    expect(browser).toHaveBeenCalledOnce();
    expect(vscode.window.showInformationMessage).not.toHaveBeenCalled();
  });

  it("AC-05: keeps Codespaces on its existing authentication path", async () => {
    vi.stubEnv("CODESPACES", "true");
    const login = createLogin();
    login.isBrokerAvailable = true;
    const codespaces = vi.spyOn(login, "loginInCodeSpace").mockResolvedValue("codespaces-token");
    expect(await login.login(["scope"])).toBe("codespaces-token");
    expect(codespaces).toHaveBeenCalledOnce();
    expect(vscode.window.showInformationMessage).not.toHaveBeenCalled();
  });

  it.each(["Broker cancelled", "AADSTS9002313: Invalid request."])(
    "AC-05: reports and propagates ATK broker failures instead of silently falling back: %s",
    async (message) => {
      const login = createLogin();
      login.isBrokerAvailable = true;
      const failure = new Error(message);
      const error = vi.spyOn(VsCodeLogInstance, "error").mockReturnValue();
      vi.spyOn(login.pca, "acquireTokenInteractive").mockRejectedValue(failure);
      const browser = vi.spyOn(login, "loginWithBrowser");
      const prompt = vi.spyOn(vscode.window, "showErrorMessage");
      await expect(login.login(["scope"])).rejects.toBe(failure);
      expect(error).toHaveBeenCalledWith(
        `${localize("teamstoolkit.codeFlowLogin.loginFailureTitle")}: ${message}`
      );
      expect(browser).not.toHaveBeenCalled();
      expect(prompt).not.toHaveBeenCalled();
    }
  );

  it.each([true, false])(
    "AC-06: preserves Token Protection failures and opens settings only on request (%s)",
    async (openSettings) => {
      const login = createLogin();
      const failure = new Error("AADSTS530084: Token Protection is required");
      vi.mocked(login.loginWithBrowser).mockRestore();
      vi.spyOn(login, "startServer").mockResolvedValue("listening");
      vi.spyOn(login.pca, "getAuthCodeUrl").mockImplementation(async () => {
        const callback = expressMocks.app.post.mock.calls[0][1];
        callback(
          { body: { code: "auth-code" } },
          { status: vi.fn().mockReturnValue({ send: vi.fn() }) }
        );
        return "https://login.microsoftonline.com/authorize";
      });
      vi.spyOn(login.pca, "acquireTokenByCode").mockRejectedValue(failure);
      const prompt = vi
        .spyOn(vscode.window, "showErrorMessage")
        .mockResolvedValue(
          openSettings ? localize("teamstoolkit.brokerAuth.openSettings") : undefined
        );
      const execute = vi.spyOn(vscode.commands, "executeCommand").mockResolvedValue(undefined);
      await expect(login.login(["scope"])).rejects.toMatchObject({ innerError: failure });
      expect(prompt).toHaveBeenCalledWith(
        localize("teamstoolkit.brokerAuth.tokenProtection"),
        localize("teamstoolkit.brokerAuth.openSettings")
      );
      if (openSettings) {
        expect(execute).toHaveBeenCalledWith(
          "workbench.action.openSettings",
          "M365AgentsToolkit.enableBrokerAuth"
        );
      } else {
        expect(execute).not.toHaveBeenCalled();
      }
    }
  );
});

describe("CodeFlowLogin.loginWithBrowser", () => {
  afterEach(() => {
    expressMocks.app.post.mockReset();
    expressMocks.app.use.mockReset();
  });

  it("requests form_post and acquires the token from the posted code", async () => {
    const codeFlowLogin = new CodeFlowLogin(
      [],
      {
        auth: {
          clientId: "fake-client-id",
          authority: "https://login.microsoftonline.com/common",
        },
      },
      0,
      "appStudio"
    );
    let authorizationRequest: any;
    let tokenRequest: any;

    vi.spyOn(codeFlowLogin, "startServer").mockResolvedValue("listening");
    vi.spyOn(codeFlowLogin.pca, "getAuthCodeUrl").mockImplementation(async (request: any) => {
      authorizationRequest = request;
      const callback = expressMocks.app.post.mock.calls[0][1];
      void callback(
        { body: { code: "auth-code" } },
        {
          end: vi.fn(),
          sendStatus: vi.fn(),
          writeHead: vi.fn(),
        }
      );
      return "https://login.microsoftonline.com/authorize";
    });
    vi.spyOn(codeFlowLogin.pca, "acquireTokenByCode").mockImplementation(async (request: any) => {
      tokenRequest = request;
      return {
        account: { homeAccountId: "fake-id" },
        accessToken:
          "eyJ0eXAiOiJKV1QifQ." +
          Buffer.from(JSON.stringify({ oid: "fake-oid" })).toString("base64") +
          ".signature",
      } as any;
    });

    const accessToken = await codeFlowLogin.loginWithBrowser(["scope1"]);

    expect(accessToken).toBeTypeOf("string");
    expect(authorizationRequest.responseMode).toBe("form_post");
    expect(tokenRequest.code).toBe("auth-code");
    expect(expressMocks.urlencoded).toHaveBeenCalledWith({ extended: false });
  });
});
