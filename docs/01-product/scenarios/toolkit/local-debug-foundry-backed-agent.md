# Debug a Foundry-backed agent locally

## Metadata

- Created: 2026-12-09T08:29:20Z
- Last updated: 2026-12-09T08:29:20Z
- Status: approved
- PM owner: summzhan
- Engineer owner: @qinzhouxu
- Scenario group: toolkit
- Scenario ID: SCN-TOOLKIT-LOCAL-DEBUG-FOUNDRY-BACKED-AGENT
- Primary goal: local-debug
- Start state: A developer has a newly generated modern agent project, possibly with deferred Foundry configuration.
- Success state: The application runs locally and accesses Foundry as the Azure CLI user, or the developer receives actionable configuration/authentication recovery guidance.
- Lifecycle phases: [local-debug]
- Visual/state reference: local-debug-foundry-backed-agent.html

## Scenario

A developer starts one of the selected template's already supported local debug
targets, including Agents Playground where that target exists. The Toolkit
resolves deferred project/model configuration before startup and the generated
application uses the local Azure CLI identity for Foundry requests.

The [Foundry template PRD](../../prd/foundry-project-agent-templates.md) owns the
requirements. This flow does not add a debug target to a workload that lacks one.

## Surfaces

- VS Code: the selected template's existing debug launch targets.
- CLI: the existing local lifecycle actions used by those targets; interactive
  input is available only in an interactive invocation.
- C#/Visual Studio and legacy projects retain their existing local flows.

## States

- Modern configuration missing: prompt for "Foundry project endpoint", "Model
  deployment name", and any required embedding deployment before application
  startup. Cancellation cancels the action; non-interactive execution reports
  the missing names and configuration location.
- Not signed into Azure CLI: explain "Sign in to Azure CLI with an account that
  can access this Foundry project, then retry local debug."
- Wrong tenant or insufficient Foundry access: explain that local requests use
  the CLI user and that a project administrator must grant the required access.
  Do not suggest model API keys or silently use application credentials.
- Ready: continue through the existing local launch flow and invoke Foundry as
  the CLI user.
- Creation options subsequently change: recognize the project's persisted modern
  configuration; do not revert its runtime or ask legacy API-key questions.
- Legacy project: continue interpreting its own lifecycle/configuration without
  adding Foundry prerequisites.

## User-visible outputs

- Writes supplied deferred values to the selected environment using existing
  environment persistence conventions:
  `FOUNDRY_PROJECT_ENDPOINT`, `FOUNDRY_MODEL_DEPLOYMENT_NAME`, and, for Azure AI
  Search, `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME`.
- Generates/updates the selected local runtime configuration from those values.
- Never persists CLI access tokens or substitutes model API-key variables.
- Presents localized missing-configuration, login, and permission guidance.
- Retains the selected template's normal launch, messages, retrieval, tools,
  streaming, citations, and feedback behavior.
- Creates no user role assignments and does not change deployed identities or
  cloud resources.

## Flow

```mermaid
flowchart TD
  Start([Start an existing local debug target]) --> Contract{Project uses modern configuration?}
  Contract -- No --> Legacy[Use unchanged legacy lifecycle]
  Contract -- Yes --> Missing{Required configuration missing?}
  Missing -- Yes --> Resolve[Prompt interactively or report missing configuration]
  Resolve -- Cancelled --> Cancel([Cancel action])
  Resolve -- Resolved --> Login[Use Azure CLI user credential]
  Missing -- No --> Login
  Login --> Identity{CLI identity available?}
  Identity -- No --> SignIn[Explain Azure CLI sign-in and retry]
  Identity -- Yes --> Run[Launch application and call Foundry]
  Run --> Access{Request authorized?}
  Access -- No --> Guidance[Explain tenant or project-access recovery]
  Access -- Yes --> Done([Agent responds through existing debug target])
```

## Validation notes

- REQ-FP-05, REQ-FP-08, REQ-FP-09, and REQ-FP-10 apply.
- L1 lifecycle tests cover deferred configuration, persistence, cancellation,
  non-interactive failures, and explicit credential selection.
- Compatibility tests cover old project env names and modern projects independently
  of the current creation options.
- Runtime tests exercise model output, tools, retrieval, streaming and
  conversation isolation for applicable template families.
- L2/L3 live validation requires a real CLI user with known allowed and denied
  Foundry access. Automated offline results must not be reported as live
  permission validation.
