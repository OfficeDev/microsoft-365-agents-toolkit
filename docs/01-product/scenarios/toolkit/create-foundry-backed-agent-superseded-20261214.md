# Create a Foundry-backed agent

## Metadata

- Created: 2026-12-09T08:29:20Z
- Last updated: 2026-12-09T08:29:20Z
- Status: superseded
- PM owner: summzhan
- Engineer owner: @qinzhouxu
- Scenario group: toolkit
- Scenario ID: SCN-TOOLKIT-CREATE-FOUNDRY-BACKED-AGENT
- Primary goal: create
- Start state: A developer starts an existing AI-template creation flow with the Foundry creation flag enabled.
- Success state: A new project contains a Foundry project-backed AI implementation and the configuration needed for local and deployed identities.
- Lifecycle phases: [create]
- Visual/state reference: create-foundry-backed-agent-superseded-20261214.html
- Supersedes: create-foundry-backed-agent.md

## Scenario

A developer creates an AI agent using an existing Foundry project and deployed
model. With `TEAMSFX_FOUNDRY_PROJECT_ENABLED=true`, the Toolkit asks for
project-based model configuration rather than model API keys. Creating the project
does not sign into Azure, call Foundry, or assign permissions.

The [Foundry template PRD](../../prd/foundry-project-agent-templates.md) owns the
requirements. This scenario covers the new creation choice, not local execution
or cloud provisioning.

### Applicable template choices

| Template id | Existing UI choice | Languages |
|---|---|---|
| `basic-custom-engine-agent` | Custom Engine Agent > Basic Custom Engine Agent | TypeScript, JavaScript, Python |
| `weather-agent` | Custom Engine Agent > Weather Agent | TypeScript, JavaScript |
| `custom-copilot-basic` | Teams Agents and Apps > General Teams Agent | TypeScript, JavaScript, Python |
| `custom-copilot-rag-customize` | Teams Agents and Apps > Teams Agent with Data > Customize | TypeScript, JavaScript, Python |
| `custom-copilot-rag-azure-ai-search` | Teams Agents and Apps > Teams Agent with Data > Azure AI Search | TypeScript, JavaScript, Python |
| `custom-copilot-rag-custom-api` | Teams Agents and Apps > Teams Agent with Data > Custom API | TypeScript, JavaScript, Python |
| `teams-collaborator-agent` | Teams Agents and Apps > Teams Collaborator Agent | TypeScript |

## Surfaces

- VS Code: existing create-project wizard and language choices.
- CLI interactive and non-interactive: the corresponding existing capabilities.
- Legacy and v4 scaffold channels must express the same gated model choice.
- Visual Studio and C# creation retain their existing behavior.

## States

- Flag disabled or template/language excluded: the existing creation flow runs.
- Modern configuration: prompt for "Foundry project endpoint" and "Model deployment
  name"; both may be left for later configuration.
- Azure AI Search: also collect or defer "Embedding deployment name"; preserve
  the existing search-service configuration.
- Invalid supplied input: identify the malformed project URL or empty/invalid
  supplied deployment input before producing a broken configuration.
- Cancellation: cancel through the existing wizard cancellation path.
- Success: create the selected language project and show its normal completion
  experience with the updated configuration guidance.

## User-visible outputs

- Creates the standard files for the chosen template plus its modern AI
  implementation; Node templates declare compatible `@azure/ai-projects` and
  identity/client dependencies; Python templates declare the corresponding
  Foundry and identity dependencies.
- Generates `env/.env.*` configuration with `FOUNDRY_PROJECT_ENDPOINT` and
  `FOUNDRY_MODEL_DEPLOYMENT_NAME`, populated from answers or left explicitly
  unconfigured. Azure AI Search also records
  `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME`.
- Generates local lifecycle and runtime configuration that reference those names,
  so omitted values are collected by the local-debug flow before application
  startup. No token, CLI credential, or model API key is copied into these files.
- Generates cloud lifecycle/Bicep configuration with
  `FOUNDRY_PROJECT_RESOURCE_ID` and `FOUNDRY_RBAC_MODE` for the provisioning flow.
  The project ARM id is separate from the HTTPS project endpoint.
- Generated README guidance identifies required existing Foundry resources,
  Azure CLI sign-in and developer access, cloud managed identity, and
  automatic/administrator-managed RBAC.
- Preserves instructions, retrieval, tool execution, per-conversation behavior,
  and Teams presentation required by the selected template.
- Makes no modifications to existing user projects, Foundry resources, or role
  assignments. Non-AI and C#/Visual Studio output remains unchanged.

## Flow

```mermaid
flowchart TD
  Start([Start existing create flow]) --> Scope{Creation flag and supported choice?}
  Scope -- No --> Legacy[Use unchanged existing flow]
  Scope -- Yes --> Config[Collect or defer Foundry project and deployment]
  Config --> Search{Azure AI Search template?}
  Search -- Yes --> Embedding[Collect or defer embedding deployment; retain search settings]
  Search -- No --> Validate[Validate supplied inputs]
  Embedding --> Validate
  Validate -- Invalid --> Config
  Validate -- Cancelled --> Cancel([Cancel creation])
  Validate -- Valid --> Render[Generate modern selected-language project]
  Render --> Done([Project created; no Azure changes])
```

## Validation notes

- REQ-FP-01 through REQ-FP-04 and REQ-FP-08 through REQ-FP-10 apply.
- L1 scenario coverage exercises all 18 language variants and the modern
  runtime/env/lifecycle/infra output contract.
- Compatibility coverage compares disabled output with the unchanged legacy
  baseline, checks unrelated/C# choices, and covers both scaffold channels.
- L2 CLI checks include interactive and non-interactive inputs, deferral,
  malformed input, and disabled legacy arguments.
- L3 VS Code checks include enabled/disabled question walks, language filtering,
  cancellation, and deferred configuration.
- Review bindings remain unaccepted until the proposed implementation and
  user-visible question changes can be reviewed together.

## Implementation review

The requester approved this future flow in chat on 2026-12-09. Scaffold bindings
and reviewed implementation fingerprints will be recorded with the gated
question/content changes. Accepting the current, pre-feature catalog here would
incorrectly record an implementation review that has not taken place.
