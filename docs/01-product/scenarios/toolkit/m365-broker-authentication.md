# Sign in to M365 with Windows broker authentication

## Metadata

- Created: 2026-12-18T03:01:49Z
- Last updated: 2026-12-18T06:15:53Z
- Status: approved
- PM owner: yajin1@microsoft.com
- Engineer owner: @HuihuiWu-Microsoft
- Scenario group: toolkit
- Scenario ID: SCN-M365-BROKER
- Primary goal: manage
- Start state: Developer needs M365 authentication in VS Code.
- Success state: ATK shows the developer signed in to M365.
- Lifecycle phases: [sign-in]
- Visual/state reference: m365-broker-authentication.html

## Scenario

A developer whose tenant requires Token Protection enables broker authentication
in ATK user settings, reloads VS Code, and signs in to M365 using WAM.
Product requirements: [REQ-01 through REQ-05](../../prd/m365-broker-authentication.md).
The user flow and acceptance criteria were approved in implementation chat.

## Surfaces

VS Code desktop on Windows. The existing M365 sign-in command remains the entry
point. macOS, Linux, and Codespaces retain their browser flows; CLI and Azure
sign-in are unchanged.

## States

- Default: browser authentication; broker setting is disabled.
- Setting changed: offer Reload Window. Dismissing does not change the active mode.
- Interactive broker login: display window-discovery guidance without blocking login.
- Success: account status becomes signed in. Cached authentication needs no window hint.
- Failure or cancellation: preserve the authentication failure and allow retry.
- Token Protection failure: explain the setting/reload and Windows CLI recovery paths.
- Broker unavailable: log the limitation and retain browser authentication.

## User-visible outputs

- User settings store the opt-in; no project files change.
- A setting-change notification offers Reload Window.
- An interactive WAM notification and ATK Output message tell the developer to
  find the Microsoft sign-in window, including through the Windows taskbar or Alt+Tab.
- AADSTS530084 recovery includes an Open Settings action.
- MSAL manages account/token persistence using the existing authentication cache.
- Sign-in does not change tenant policies or remove the account from Windows.

## Flow

```mermaid
flowchart TD
  Start[Open ATK user settings] --> Enable[Enable broker authentication]
  Enable --> Reload{Reload Window?}
  Reload -->|Not now| Existing[Keep current authentication mode]
  Reload -->|Reload| SignIn[Run M365 sign-in]
  SignIn --> Available{Windows broker available?}
  Available -->|Yes| Hint[Show window hint and start WAM]
  Available -->|No| Browser[Use existing browser flow]
  Hint --> Complete[Complete Microsoft sign-in]
  Browser --> Complete
  Complete --> Success[ATK shows signed-in account]
  Browser -->|AADSTS530084| Recovery[Open broker setting or use Windows CLI]
```

## Validation notes

REQ-01 through REQ-05 are covered by the
[scenario spec](../../../03-specs/scenarios/toolkit/m365-broker-authentication.md).
Command-level automated tests cover configuration changes, routing, hints and
error recovery. Real UI smoke requires a Windows device, an M365 account in a
Token Protection tenant, and stable VS Code without proposed-API overrides.
Verify that Alt+Tab/taskbar can reach WAM, complete sign-in, and check account
status. Also check notification dismissal, cancellation and reload dismissal.
The tenant-policy smoke requires human credentials and remains a release check.
