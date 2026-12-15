# Create a Foundry-backed agent

## Metadata

- Created: 2026-12-14T06:23:45Z
- Last updated: 2026-12-14T06:23:45Z
- Status: approved
- PM owner: summzhan
- Engineer owner: @qinzhouxu
- Scenario group: toolkit
- Scenario ID: SCN-TOOLKIT-CREATE-FOUNDRY-BACKED-AGENT
- Primary goal: create
- Start state: A developer starts an existing AI-template creation flow and chooses a model connection.
- Success state: A new project uses the explicitly selected connection; Azure OpenAI and OpenAI remain available with their existing defaults and output.
- Lifecycle phases: [create]
- Visual/state reference: create-foundry-backed-agent.html

## Scenario

A developer creates an AI agent using Azure OpenAI, OpenAI, or an existing
Foundry project and deployed model. This redesign replaces only the creation
flag decision in the current scenario: Foundry becomes an explicit connection
option, not a replacement for existing connections.

The existing Azure OpenAI default, template/language matrix, cancellation, folder,
project-name and downstream launch flows are unchanged. The TypeScript
Collaborator retains Azure OpenAI and adds Foundry; it does not gain a new OpenAI
implementation. C#/Visual Studio stays unchanged.

When Foundry is selected, the project/model, deferred configuration, explicit
local/deployed identity, RBAC and output contracts remain as described by the
[previous contract](create-foundry-backed-agent-superseded-20261214.md). Creating the project does not
sign into Azure, call Foundry, or assign permissions.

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
- CLI interactive and non-interactive: existing capabilities plus
  `--llm-service llm-service-foundry`; existing OpenAI/Azure OpenAI options remain.
- Legacy and v4 scaffold channels must express the same connection choice.
- Visual Studio and C# retain their existing behavior.

## States

- Connection selection: show "Azure OpenAI", "OpenAI" and "Microsoft Foundry
  (project + Microsoft Entra ID)" where both legacy providers already exist.
  Keep Azure OpenAI first and the default.
- Collaborator selection: offer Azure OpenAI and Foundry only.
- Azure OpenAI/OpenAI selected or provider omitted: retain existing provider
  questions and output; do not ask for Foundry configuration.
- Foundry selected: ask for "Foundry project endpoint (New Foundry)" and "Model
  deployment name"; both may be left for later configuration. Azure AI Search
  additionally collects or defers the embedding deployment name.
- Endpoint help: explain that the New Foundry view is needed to locate a
  compatible project endpoint. Switching the portal view does not automatically
  migrate a classic resource; never turn a resource endpoint into a guessed
  project URL.
- Invalid supplied input: identify the malformed project URL or deployment input
  before producing a broken configuration.
- Cancellation: cancel through the existing wizard path.
- Success: create the selected connection and language project.

## User-visible outputs

- Azure OpenAI/OpenAI selections produce the existing files, dependencies,
  instructions, environment names and authentication; unchanged legacy output
  is compared with the immutable pre-Foundry baselines.
- Foundry selection produces the modern runtime, SDK dependencies, local/cloud
  lifecycle files and Bicep, including `FOUNDRY_PROJECT_ENDPOINT`,
  `FOUNDRY_MODEL_DEPLOYMENT_NAME`, applicable
  `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME`, `FOUNDRY_PROJECT_RESOURCE_ID` and
  `FOUNDRY_RBAC_MODE`. No model API key is requested for this selection.
- Existing Foundry-created projects retain their persisted runtime/lifecycle
  contract; removing the creation flag does not rewrite any existing project.
- No extra files or role-assignment module are emitted for legacy connections.
- Non-AI and C#/Visual Studio output remains unchanged.

## Flow

```mermaid
flowchart TD
  Start([Start existing create flow]) --> Scope{Supported template and language?}
  Scope -- No --> Legacy[Use unchanged existing flow]
  Scope -- Yes --> Provider{Choose model connection; default Azure OpenAI}
  Provider -- Azure OpenAI or OpenAI --> Existing[Collect existing configuration and render unchanged output]
  Provider -- Foundry --> Config[Collect or defer project endpoint and model deployment]
  Config --> Search{Azure AI Search template?}
  Search -- Yes --> Embedding[Collect or defer embedding deployment; retain search settings]
  Search -- No --> Validate[Validate supplied inputs]
  Embedding --> Validate
  Validate -- Invalid --> Config
  Validate -- Cancelled --> Cancel([Cancel creation])
  Validate -- Valid --> Render[Generate modern selected-language project]
  Render --> Done([Project created; no Azure changes])
  Existing --> Done
```

## Validation notes

- The requester approved the provider/default/platform choices in chat on
  2026-12-14. The existing Foundry PRD and its local-debug/provision goals remain
  applicable; its rollout requirements are revised to explicit provider selection.
- L1 tests cover three-way connection selection, omitted-provider defaults,
  both scaffold channels, CLI options and legacy/C#/VS compatibility.
- Existing modern runtime/tool/RAG tests remain applicable; the provider
  decision must not change those runtime capabilities.
- L2/L3 validate the visible picker and real non-interactive CLI invocation.
- This proposal does not claim an implementation fingerprint review.
