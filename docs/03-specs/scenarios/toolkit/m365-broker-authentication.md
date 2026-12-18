# M365 broker authentication

- Status: approved
- Domain: authentication (VS Code surface)
- Scenario ID: SCN-M365-BROKER
- Workflow: M365 sign-in with optional Windows WAM
- Product contract: [scenario](../../../01-product/scenarios/toolkit/m365-broker-authentication.md)
- Approval: user approved AC-01 through AC-06 in implementation chat.

## Acceptance Criteria

| ID | Runtime | Purpose | Gate | Harness | Given / When | Then |
|---|---|---|---|---|---|---|
| AC-01 | L1 | surface | required | Vitest / VS Code mock | Extension configuration is registered | `M365AgentsToolkit.enableBrokerAuth` is application-scoped, defaults false, and explains Windows, reload and background-window limitations |
| AC-02 | L1 | scenario | required | Vitest / VS Code mock | Broker setting changes | Offer Reload Window; execute reload only when selected; do not mutate the active client |
| AC-03 | L1 | scenario | required | Vitest / MSAL boundary fake | Broker enabled and available on Windows; sign-in requested | Use interactive MSAL without reading or declaring the nativeWindowHandle proposal |
| AC-04 | L1 | scenario | required | Vitest / MSAL boundary fake | Interactive WAM login starts | Show a non-blocking notification and Output hint before acquisition; silent token acquisition shows neither |
| AC-05 | L1 | compatibility | required | Vitest / MSAL boundary fake | Broker disabled/unavailable, unsupported OS, or Codespaces | Preserve browser flow; log unavailable broker when requested; propagate actual broker failures |
| AC-06 | L1 | scenario | required | Vitest / VS Code mock | Authentication fails with AADSTS530084 | Preserve failure and show setting/reload plus Windows CLI guidance; Open Settings targets the broker setting |

AC-03 additionally requires a Windows packaging smoke: build the extension and
verify that `out/src/msal-node-runtime.node` and `out/src/msalruntime.dll` are
present. Resolve the runtime package through its dependency rather than scanning
symlinked `node_modules`; fail packaging when required native files are missing.

## Composed operations

This is a surface-only change to existing M365 MSAL authentication, not a new
engine operation. External identity constraints remain owned by
[Identity & Login](../../../02-architecture/external-dependencies/identity-and-login.md).

## Flow

Use the [product flow](../../../01-product/scenarios/toolkit/m365-broker-authentication.md#flow).
Choose the authentication mode when constructing the MSAL client; later setting
changes do not alter that client before reload. Native broker availability,
not the legacy environment flag, determines interactive login routing.

## Boundary

No CLI or Azure-account changes, no macOS broker, no automatic login on toggling,
no native window discovery, and no removal of unrelated VS Code proposals.

## Invariants

- No access to `vscode.window.nativeHandle` and no `nativeWindowHandle` declaration.
- The default is browser authentication even if `TEAMSFX_BROKER_AUTH=true`.
- Never wait for dismissal of a window-discovery notification before starting WAM.
- Preserve existing tenant, scopes, account cache and error telemetry behavior.
- Do not silently downgrade an actual broker login failure to browser login.
- Broker silent requests carry a correlation ID and record their start and final
  outcome at Debug level, without logging tokens, claims or account identifiers.
- The native runtime logger is process-wide and can receive diagnostics from
  VS Code's built-in Microsoft Authentication extension. Non-PII MSAL diagnostics
  are Debug-level when the broker is enabled, not attributed to an ATK operation
  solely by their native severity or error code. Failures returned by ATK's own
  broker sign-in are logged as errors and still propagate to the caller.
  Browser-mode MSAL error logging is unchanged.
