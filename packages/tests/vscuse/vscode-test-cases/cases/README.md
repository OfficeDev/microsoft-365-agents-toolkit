# Semantic VScUse Case Bundles

These YAML files exercise the proposed
[`compile-vscuse-case-bundles`](../../../../../docs/03-specs/operations/product/compile-vscuse-case-bundles.md)
contract. They are compiler inputs, not native `vscuse execute` plans.

See [`legacy-case-mapping.md`](legacy-case-mapping.md) for the generated case to legacy plan
migration inventory and coverage status.

## Initial coverage

| File                                  | Template family                       | Cases | Contract pressure                                                                            |
| ------------------------------------- | ------------------------------------- | ----: | -------------------------------------------------------------------------------------------- |
| `weather-agent.yml`                   | Custom Engine Agent                   |    12 | full LLM x language x Teams launch matrix, Azure lifecycle, Copilot remote/local, Playground |
| `basic-custom-engine-agent.yml`       | Custom Engine Agent                   |     9 | TypeScript, JavaScript, and Python against remote Teams, local Teams, and Playground         |
| `default-bot.yml`                     | Teams Bot                             |     9 | current Teams selector path, three languages, lifecycle boundaries, and chat validation      |
| `default-message-extension.yml`       | Teams Message Extension               |     6 | current Teams selector path, two languages, lifecycle boundaries, and launch profiles        |
| `non-sso-tab.yml`                     | Teams Tab                             |     3 | page activation instead of chat, local certificate trust, and generated-file recreation      |
| `general-teams-agent.yml`             | General Teams Agent                   |    17 | both LLM branches, three languages, Teams lifecycle matrix, Playground, and Copilot samples  |
| `da-no-action.yml`                    | Declarative Agent                     |     1 | negative file assertions, Copilot agent discoverability                                      |
| `da-mcp-server.yml`                   | Declarative Agent with MCP action     |     1 | no-auth Microsoft Learn MCP, dynamic discovery, Copilot preview                              |
| `da-mcp-auth-modes.yml`               | Declarative Agent with MCP action     |     3 | static OAuth, DCR and Entra SSO with authenticated Copilot tool calls                        |
| `da-mcp-dcr-update.yml`               | Declarative Agent with MCP action     |     1 | DCR registration updates and subsequent Copilot tool calls                                   |
| `da-api-plugin-from-scratch.yml`      | Declarative Agent with new API action |     2 | language branches and no-auth API plugin output                                              |
| `da-api-plugin-from-existing-api.yml` | Declarative Agent with existing API   |     4 | no auth, API key, bearer, OAuth provision, and remote preview                                |

## Basic CEA Foundry coverage

Basic CEA now has 36 cases: the existing 23 OpenAI/Azure OpenAI cases and 13
Foundry project cases. TypeScript and JavaScript each add Playground, local/remote
Teams, and local/remote Copilot; Python adds Playground and local/remote Teams.
The Foundry steps share provider inputs, SDK/output checks, local CLI-user
preparation, and current-turn reply assertions without rewriting legacy plans.

Remote Foundry lifecycle inputs use `projectEnvironment` to update the existing
`env/.env.dev` entries. Do not use `remoteEnvironment`: that operation adds App
Service settings to Bicep and must not overwrite the template's parameterized
model settings. Set `FOUNDRY_RBAC_MODE`; the lifecycle computes
`FOUNDRY_MANAGE_ROLE_ASSIGNMENTS`.

Current-turn Copilot checks move the pointer to the measured composer after the
owned message is sent so response hover popups cannot cover the answer. This
does not click, navigate or edit the conversation, and it does not weaken the
current-turn reply assertion.

[The focused tracker](https://github.com/OfficeDev/microsoft-365-agents-toolkit-test/issues/56627)
records live validation results and outstanding work. See the owning operation
spec for VCB-244 through VCB-247 and the execution guide for the existing tenant
inputs.

## Remaining Foundry template coverage

The other six advertised families add 60 Foundry cases alongside the Basic CEA
coverage:

| Family              | Additional Foundry cases |
| ------------------- | -----------------------: |
| Weather             |                       10 |
| General Teams Agent |                       15 |
| RAG Customize       |                       15 |
| Azure AI Search     |                        9 |
| Custom API          |                        9 |
| Collaborator        |                        2 |

Each case covers an existing language/target cell, not a duplicate for each legacy
provider. Applicable Copilot flags and Python preparation are retained. The four
legacy missing/invalid-model-key feature cases are not cloned into the keyless
provider.

Search cases additionally require `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME` and an
existing compatible Search fixture. Search API-key authentication stays separate
from keyless Foundry chat/embeddings. Do not run indexer setup or change a shared
index merely to make a case pass.

The model file is template-specific: Weather uses `src/agent.*`, Collaborator
uses `src/utils/config.ts`, and the other families use `src/config.*`. Python
Custom API dependencies are in root `requirements.txt`; the other Python
families use `src/requirements.txt`. General Teams checks retain the recorded
reply-thread navigation rather than replacing it with a personal-chat assertion.

## Model findings

Authoring these fixtures exposed six gaps in the first contract draft:

1. Product Scenario IDs do not yet exist for every scaffold package. Contract-only cases therefore
   use an active engineering Scenario ID, or an AC ID when the Scenario Spec has no stable ID yet.
2. Hidden questions such as `mcpServerType` may have one available value without displaying a UI
   interaction. Cases omit questions that the user is not prompted to answer; the compiler does not
   duplicate their hidden state. Runtime-discovered local MCP server IDs remain unsupported.
3. Dynamic discovery requires asserting that static tool files are absent. File checks therefore
   support `exists: false`, mutually exclusive with content assertions.
4. The current VS Code create surface may append conditional questions that are not present in the
   v4 template question file. MCP static OAuth asks for client ID, client secret, and optional
   scopes; Entra SSO asks only for client ID; None asks no credential questions. Cases author these
   prompted answers in their observed order; the semantic adapter resolves their visible UI labels.
5. Local debug, remote preview, and Agents Playground all start through VS Code F5. A target therefore
   declares the exact launch title visible after template rendering and `profileSelection: first` or
   `profileSelection: second` for its position after filtering. The semantic adapter maps those
   authored values to lifecycle prerequisites and reusable UI components without inferring picker
   order from the scaffold template.
6. F5 completion and experience activation are distinct failure domains. A target starts its launch
   profile; an explicit `open` declares whether it activates an app or agent and whether it must
   converge to chat or page readiness. The current Teams adapter handles a fresh Add/Open path;
   other entry states require their own deterministic adapter. A `chat` check then sends one turn and
   validates the visible response; `replied: true` supports response-only bots while stable content
   proves capability outcomes.

The default setup parses, validates, and expands these sources, then resolves their semantic steps
through the compiler-owned adapter and reusable components into independent runnable VScUse
plans. The case YAML is the only authored template/scenario source. Setup prints the generated-plan
diff before transactionally updating only manifest-owned files. A custom semantic-step adapter may
still be injected by focused compiler and writer tests.

Sources that require the same compatibility switch in every case declare unique `NAME=true` or
`NAME=false` entries in root `featureFlags`. A case that alone needs a switch declares its own
`featureFlags`; the compiler merges those with the root defaults and emits the existing VScUse
`feature_flag:` plan metadata convention only for that generated plan. Before execution,
`engine/prepare-vscuse-config.cjs` copies those tags into a temporary run config without changing
the shared config or another case's environment.

General scenario identity resolution is not implemented yet; the current fixtures retain their
checked-in product or engineering scenario IDs. Local MCP selection is omitted until the test
environment owns a deterministic MCP server interaction fixture.
