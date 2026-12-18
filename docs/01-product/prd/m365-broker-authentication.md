# M365 broker authentication in VS Code

## Metadata

- Status: approved
- Created: 2026-12-18T03:01:49Z
- Last updated: 2026-12-18T06:15:53Z
- PM owner: yajin1@microsoft.com
- Engineer owner: @HuihuiWu-Microsoft
- Owner source: ../owner.md
- Related request: [#17023](https://github.com/OfficeDev/microsoft-365-agents-toolkit/issues/17023); user flow and acceptance criteria approved in implementation chat.

## Problem

Developers in tenants enforcing Conditional Access Token Protection cannot use
the extension's browser-based M365 login. The existing experimental broker path
requires a proposed VS Code API unavailable to the released extension.

## Goals

Allow developers to opt into Windows Web Account Manager (WAM) authentication
from stable VS Code without weakening tenant policy.

## Non-goals

macOS broker support, Azure-account changes, CLI changes, automatic sign-in on
setting changes, and parenting or foregrounding native windows.

## Users and scenario map

Developers signing in to M365:
[broker sign-in](../scenarios/toolkit/m365-broker-authentication.md).

## Requirements

- REQ-01: Provide a user-level broker setting, disabled by default, replacing the
  VS Code environment-variable opt-in. Changing it offers a window reload;
  dismissal keeps the active authentication mode unchanged until reload.
- REQ-02: Use WAM on supported Windows hosts when enabled and available.
  Otherwise retain browser authentication and log broker unavailability.
- REQ-03: Before interactive WAM login, show a non-blocking notification and
  Output hint explaining that the sign-in window may be behind VS Code.
- REQ-04: Remove the broker's proposed window-handle API dependency.
- REQ-05: Explain recovery from AADSTS530084: enable broker authentication and
  reload, or use the Windows CLI. Provide an action opening the setting.

## Success metrics

The stable extension can complete an interactive M365 login on a Windows device
in a Token Protection tenant. Default and unsupported-host login remain usable.

## Constraints and risks

The broker dialog has no VS Code parent and may appear behind other windows.
Cached sign-ins may complete silently. Actual broker failures must remain
visible rather than silently falling back to browser authentication.

## Open questions

None. The implementation chat approved reload-on-change, notification plus
Output guidance, AADSTS530084 recovery, and replacing the VS Code environment flag.
