# ADR-0003 — Native broker (WAM) gating policy

- **Status:** Accepted
- **Date:** 2026-05-27
- **Source:** [`../external-dependencies/identity-and-login.md` §3](../external-dependencies/identity-and-login.md#3-open-questions-candidates-for-adrs)

## Context

The native Windows broker (WAM) is loaded on a different policy per surface
(see fact-page §1.3):

- **VS Code:** off by default; historically opted in via `TEAMSFX_BROKER_AUTH`.
- **CLI:** on by default whenever the platform is Windows and the plugin loads; silent fallback otherwise.

This asymmetry was not designed; it grew. Question: should VS Code also
default to on (with an off-switch for the rare regression), or should the CLI
also be opt-in (consistency at the cost of UX), or is the asymmetry actually
correct given each surface's risk tolerance?

## Options considered

- **A —** VS Code defaults to on; both surfaces share the same flag for opt-out.
- **B —** Both surfaces opt-in via the same flag (CLI behavior changes).
- **C —** Status quo, but document the asymmetry as deliberate with a justification per surface.

## Decision

Use option C: preserve deliberate per-surface defaults. VS Code uses the
application-scoped `M365AgentsToolkit.enableBrokerAuth` user setting, off by
default, instead of the environment flag. The user must reload the window to
change the active MSAL configuration. CLI policy remains unchanged.

The user approved this scope in the implementation discussion for
[#17023](https://github.com/OfficeDev/microsoft-365-agents-toolkit/issues/17023).
The [product contract](../../01-product/prd/m365-broker-authentication.md)
owns the setting-change and sign-in experience.

## Consequences

VS Code can ship optional Windows WAM support without changing default login
behavior or requiring the proposed `nativeWindowHandle` API. Parentless WAM
windows may open behind VS Code, requiring explicit user guidance. Sharing the
underlying login plumbing remains a separate decision under ADR-0002.
