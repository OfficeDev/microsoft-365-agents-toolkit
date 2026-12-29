# Operation — `compile-vscuse-case-bundles`

- **Status:** Implemented
- **Product behavior change:** none; this operation defines test sources and generates VscUse plans.
- **Related contracts:** [scenario model](../../../01-product/scenarios/README.md),
  [`inspect-scaffold-catalog`](../scaffolding/inspect-scaffold-catalog.md)

## Purpose

Define several validation cases for exactly one template in one concise YAML file. Reusable atomic
steps are defined once at the file level, while every case explicitly owns its ordered step
references. The YAML is the reviewable source of truth; a compiler adapts the authored semantic
question IDs, option IDs, accounts, lifecycle inputs, and launch titles to reusable UI components,
then emits one existing-format VscUse JSON plan per case. The VscUse runner, recordings,
screenshots, and shared groups remain unchanged.

## Decision

| Option                                      | Decision     | Reason                                                                                  |
| ------------------------------------------- | ------------ | --------------------------------------------------------------------------------------- |
| Make YAML a native VscUse runner format     | Rejected     | Requires changing the external runner and duplicates its plan model.                    |
| Compile semantic YAML to current JSON plans | **Selected** | Reuses UI components, recorded interactions, variables, and current CI.                 |
| Put VscUse group IDs directly in YAML       | Rejected     | Group filenames and plan IDs are implementation details and already vary across cases.  |
| Inherit one file-level execution sequence   | Rejected     | Hides each case's actual behavior and conflates reusable definitions with control flow. |
| Define reusable multi-step sequence macros  | Rejected     | Adds nested control flow when named atomic steps provide sufficient reuse.              |

## Current Implementation Limits

The root object, case objects, and semantic step-definition objects are closed schemas. Check
assertions, check expectations, provision input groups, and `deploy.with` are also closed by their
semantic adapters. Other nested `with` objects are currently consumed field by field rather than
rejected for every unknown field. In particular, the compiler currently accepts an empty scaffold
`answers` array, an empty non-initial `checks.with` array, and unused nested fields on login,
target, and open definitions. Authors must not rely on those accepted-but-unused
values; complete nested closure remains follow-up validation work.

Text answers generally accept any string. `appName` is the exception: it must use an expression
that initializes `app_name` with one Linux workspace path segment, such as
`${{var:app_name:vscuse_app_#####}}`, because mandatory workspace checks and later adapters
reference `${{var:app_name}}`. Literal, unresolved, absolute, and path-like app names fail
compilation.

The compiler validates known question IDs, option IDs, answer types, value shapes, duplicate
questions, and secret expressions, and it preserves authored answer order. It does not maintain a
per-template question graph, so it cannot prove that an authored selector path is complete or that
all conditional questions are in the correct order. The generated prompt assertions detect an
incorrect path at execution time. Parser and structural diagnostics include a source path and YAML
path and may be aggregated; semantic adapter compilation currently stops at the first error and
returns only a stable code and redacted message.

The Teams Agent with Data templates hardcode `gpt-3.5-turbo`, and `text-embedding-ada-002` for
Azure AI Search, on their OpenAI branch. Generated cases replace the unsupported chat model with
`gpt-4o-mini` before launch and redirect the OpenAI client to the Azure OpenAI v1-compatible
endpoint. The embedding deployment remains unchanged because the test resource hosts it under the
template's existing name.

## YAML Contract

```yaml
version: 1

steps:
  scaffold-ts:
    type: scaffold
    with:
      template: weather-agent
      answers:
        - question: projectType
          value: custom-engine-agent-type
        - question: customEngineAgent
          value: weather-agent
        - question: llmService
          value: llm-service-azure-openai
        - question: azureOpenAIKey
          type: text
          value: "${{secret:AZURE_OPENAI_API_KEY}}"
        - question: azureOpenAIEndpoint
          type: text
          value: "${{env:AZURE_OPENAI_ENDPOINT}}"
        - question: azureOpenAIDeploymentName
          type: text
          value: "${{env:AZURE_OPENAI_MODEL}}"
        - question: language
          value: typescript

  check-scaffold:
    type: checks
    with:
      - type: file
        path: m365agents.yml
        expect:
          exists: true
          contains: ["provision:", "deploy:"]
          notContains: ["oauth/register"]
      - type: file
        path: appPackage/manifest.json
        expect:
          exists: true

  login-azure:
    type: login
    with:
      type: azure
      account: "${{env:AZURE_ACCOUNT_NAME}}"
      password: "${{secret:AZURE_ACCOUNT_PASSWORD}}"

  login-m365:
    type: login
    with:
      type: m365
      account: "${{env:M365_ACCOUNT_NAME}}"
      password: "${{secret:M365_ACCOUNT_PASSWORD}}"

  provision-arm:
    type: provision
    with:
      arm:
        targetResourceGroupName: "+ New resource group"
        newResourceGroupName: "${{var:app_name}}-rg"
        newResourceGroupLocation: "${{env:RESOURCE_GROUP_REGION}}"

  deploy:
    type: deploy

  remote-preview:
    type: target
    with:
      profile: "Launch Remote in Teams (Chrome)"
      profileSelection: first

  open-app:
    type: open
    with: { kind: app, destination: chat }

  check-remote-preview:
    type: checks
    with:
      - type: chat
        send: What is the weather in Seattle?
        expect:
          replied: true
          contains: [Seattle]

cases:
  - id: weather-ts-remote
    scenarioId: SCN-TEAMS-WEATHER-REMOTE-PREVIEW
    steps:
      - scaffold-ts
      - check-scaffold
      - login-azure
      - login-m365
      - provision-arm
      - deploy
      - remote-preview
      - open-app
      - check-remote-preview
```

The example scenario ID identifies the target behavior as the case's primary validation goal;
scaffold, login, provision, and deploy may be setup for that goal. The current compiler preserves
this required ID in generated metadata but does not yet resolve it against the scenario documents.

`bundleId` is intentionally absent. Its original purpose was to identify the source file and its
generated outputs, but the repository-relative YAML path already provides that identity. Generated
plan filenames use `<normalized-scaffold-template>--<case-id>.json`, so another authored ID would
only duplicate information.

## Field Semantics

| Field                                                   | Rule                                                                                                                                                                                                                                                                                                               |
| ------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `version`                                               | Required; first version is `1`.                                                                                                                                                                                                                                                                                    |
| `featureFlags`                                          | Optional non-empty list of unique `NAME=true` or `NAME=false` compatibility switches inherited by every case and emitted as `feature_flag:` plan metadata.                                                                                                                                                         |
| `steps`                                                 | Required non-empty map of unique step names to atomic semantic step definitions.                                                                                                                                                                                                                                   |
| `steps.<name>.type`                                     | Required; one of `scaffold`, `login`, `provision`, `deploy`, `pythonEnvironment`, `localEnvironment`, `playgroundEnvironment`, `localUserEnvironment`, `removeWorkspaceFile`, `workflowVersion`, `configureTypeSpecAction`, `configurePluginManifest`, `validateManifest`, `share`, `target`, `open`, or `checks`. |
| `steps.<name>.with`                                     | Step-local input consumed by the definition's semantic adapter. Provision and check inputs are closed; see current implementation limits for other nested objects.                                                                                                                                                 |
| `cases`                                                 | One or more explicit cases for the file's single scaffold template. V1 has no matrix expansion.                                                                                                                                                                                                                    |
| `case.id`                                               | Required and unique within the file. Combined with the resolved scaffold template for the generated plan name.                                                                                                                                                                                                     |
| `case.scenarioId`                                       | Required non-empty product/engineering Scenario ID; copied to generated metadata without current doc lookup.                                                                                                                                                                                                       |
| `case.steps`                                            | Required ordered references containing exactly one `scaffold`. Inline definitions and overrides are invalid.                                                                                                                                                                                                       |
| `case.gate`                                             | Optional execution gate: `pr`, `scheduled`, or `manual`; default is `pr`.                                                                                                                                                                                                                                          |
| `case.featureFlags`                                     | Optional non-empty list of unique case-local compatibility switches. These are merged with bundle-level defaults, and duplicate names across the two scopes are invalid.                                                                                                                                           |
| `case.plainOpenAIEnvironment`                           | Optional boolean. When true, tag this plan `app_env:plain_openai` so its local app does not inherit the runner's Azure OpenAI endpoint.                                                                                                                                                                            |
| `scaffold.with.template`                                | Required stable v4 template ID, such as `weather-agent`.                                                                                                                                                                                                                                                           |
| `scaffold.with.answers`                                 | Required ordered array of `{ question, type?, value }` entries representing the executed prompt path. Current validation permits an empty array.                                                                                                                                                                   |
| `answers[].question`                                    | Stable selector or create-question key. Each key may occur at most once in one scaffold definition.                                                                                                                                                                                                                |
| `answers[].type`                                        | Optional UI type: `singleSelect`, `multiSelect`, or `text`; defaults to `singleSelect`.                                                                                                                                                                                                                            |
| `answers[].value`                                       | One supported option ID, a non-empty option-ID list, or a string compatible with the authored question type. Secret questions require `${{secret:NAME}}`.                                                                                                                                                          |
| `login.with.type`                                       | Required provider for this login step: `azure` or `m365`.                                                                                                                                                                                                                                                          |
| `login.with.account`                                    | Required `${{env:NAME}}` expression identifying the exact account used by the selected provider recipe.                                                                                                                                                                                                            |
| `login.with.password`                                   | Required `${{secret:NAME}}` expression for the selected account.                                                                                                                                                                                                                                                   |
| `file.path`                                             | Required workspace-relative path to one generated file.                                                                                                                                                                                                                                                            |
| `file.expect.exists`                                    | Optional boolean. `false` asserts absence and cannot be combined with content expectations.                                                                                                                                                                                                                        |
| `file.expect.contains`                                  | Optional non-empty list of literal UTF-8 substrings that must all occur.                                                                                                                                                                                                                                           |
| `file.expect.notContains`                               | Optional non-empty list of literal UTF-8 substrings that must all be absent.                                                                                                                                                                                                                                       |
| `provision.with.arm`                                    | Presence means Azure resources are required. Keys come from the operation-owned ARM question set below.                                                                                                                                                                                                            |
| `provision.with.apiKey`                                 | API-key value as a required `${{secret:NAME}}` expression; supported only by the existing-API template adapter.                                                                                                                                                                                                    |
| `provision.with.oauth`                                  | Existing-API OAuth credentials: `clientId` uses `${{env:NAME}}`; `clientSecret` uses `${{secret:NAME}}`.                                                                                                                                                                                                           |
| `provision.with.environment`, `deploy.with.environment` | Optional literal `none`, declaring that the project exposes a single selectable environment so the toolkit auto-selects it and shows no picker. Orthogonal to the input groups above; omitting it emits the recorded `dev` selection.                                                                              |
| `configureTypeSpecAction.with.action`                   | Required: `github-issues`, `github-oauth-with-reference-id`, or `github-oauth-without-reference-id`. The adapter owns `src/agent/main.tsp` and the exact transformation; authors cannot provide a path, line number, or source text.                                                                               |
| `target.with.profile`                                   | Required for every `target`; the exact launch-configuration title visible in the VS Code F5 picker.                                                                                                                                                                                                                |
| `target.with.openAgentCardIfOffered`                    | Legacy `true` accepted for Copilot Chrome profiles; new cases omit it. Handling the current packaged agent's optional Add/Open card is part of every Copilot Chrome target, independent of the test account.                                                                                                       |
| `open.with.kind`                                        | Required activation object: `app` or `agent`.                                                                                                                                                                                                                                                                      |
| `open.with.destination`                                 | Required converged destination: `chat` or `page`.                                                                                                                                                                                                                                                                  |
| `chat.send`                                             | Required string sent as one user turn through the active target's chat adapter. Authors should use a non-empty message; current validation permits an empty string.                                                                                                                                                |
| `chat.allowAction`                                      | Optional literal `true`; after a Copilot message, accepts the deterministic capability-consent prompt.                                                                                                                                                                                                             |
| `chat.connectOAuth`                                     | Optional literal `true` for a prepared static-OAuth or DCR MCP fixture in Copilot. Opens its recorded Sign in card; DCR additionally authorizes the dynamic client at the facade. Mutually exclusive with `allowAction`; never emitted for Entra SSO.                                                              |
| `chat.expect`                                           | Optional for `chat` only; omitting it sends the message without asserting the reply so a later assertion can observe the surface the message produced.                                                                                                                                                             |
| `chat.expect.replied`                                   | Optional boolean. `true` requires one completed, non-empty assistant response; `false` emits no response assertion.                                                                                                                                                                                                |
| `chat.expect.validResponse`                             | Optional literal `true`. Implies a completed response and emits `@assertion agent has valid response.` without a literal substring exclusion.                                                                                                                                                                      |
| `chat.expect.contains`                                  | Optional non-empty list of literal visible substrings that must all occur in the completed response.                                                                                                                                                                                                               |
| `chat.expect.notContains`                               | Optional non-empty list of literal visible substrings that must all be absent from the completed response.                                                                                                                                                                                                         |
| `chat.expect.nonEmptyFields`                            | Optional non-empty list of unique flat JSON field names. Each field must appear with a non-empty string value in the current completed tool result; missing, null, empty and whitespace-only values fail. No literal value or formatting is prescribed.                                                            |
| `browser.expect.role`                                   | Required non-empty accessible role for an element visible after a target operation.                                                                                                                                                                                                                                |
| `browser.expect.name`                                   | Exact non-empty accessible name for that visible browser element. Exactly one of `name` or `namePrefix` is required.                                                                                                                                                                                               |
| `browser.expect.namePrefix`                             | Non-empty prefix for a dynamic accessible name. Exactly one of `name` or `namePrefix` is required.                                                                                                                                                                                                                 |
| `page.expect.contains`                                  | Required non-empty list of literal visible substrings that must all occur on the page the current target opened.                                                                                                                                                                                                   |
| `removeWorkspaceFile.with.path`                         | Required workspace-relative path to one generated file the operation deletes, so a later operation can be observed recreating it.                                                                                                                                                                                  |
| `workflowVersion.with.version`                          | Required literal `v1.9`; the compiler-owned mutation replaces and verifies the top-level `version` in `m365agents.yml` so compatibility behavior can be tested without installing an old extension.                                                                                                                |
| `share.with.operation`                                  | Required `grant` or `revoke` for successful sharing; omitted for the legacy unsupported-workflow error recipe.                                                                                                                                                                                                     |
| `share.with.scope`                                      | `users` or `tenant` for a successful grant; `users` for revoke and legacy error coverage.                                                                                                                                                                                                                          |
| `share.with.email`                                      | Required `${{env:NAME}}` expression for user sharing/removal; forbidden for tenant sharing.                                                                                                                                                                                                                        |
| `share.with.expectError`                                | Optional literal `unsupportedWorkflowVersion` selects the existing negative recipe; otherwise the explicit operation must assert successful sharing.                                                                                                                                                               |

Step definitions own all authored operation input. A case owns only case metadata and the ordered
names of the definitions it executes. Definitions are atomic: they cannot reference other steps or
expand into a sequence. A definition may be referenced by multiple cases or repeated within one
case. A case cannot change a referenced definition; when two cases need different input, the file
declares two named definitions, such as `scaffold-ts` and `scaffold-js`.

## Step Semantics

The file-level `steps` map owns reusable atomic definitions; each `case.steps` list owns control
flow. A definition is an object with a semantic `type` and optional type-specific fields:

```yaml
steps:
  scaffold-ts:
    type: scaffold
    with:
      template: weather-agent
      answers:
        - { question: projectType, value: custom-engine-agent-type }
        - { question: customEngineAgent, value: weather-agent }
        - { question: llmService, value: llm-service-azure-openai }
        - { question: language, value: typescript }
  check-scaffold:
    type: checks
    with:
      - type: file
        path: m365agents.yml
        expect:
          exists: true
          contains: ["provision:"]
          notContains: ["oauth/register"]
  remote-preview:
    type: target
    with:
      profile: "Launch Remote in Teams (Chrome)"
      profileSelection: first
  open-app:
    type: open
    with: { kind: app, destination: chat }
  check-remote-preview:
    type: checks
    with:
      - type: chat
        send: What is the weather tomorrow?
        expect:
          replied: true
          contains: [weather]

cases:
  - id: weather-remote
    scenarioId: SCN-TEAMS-WEATHER-REMOTE-PREVIEW
    steps:
      [
        scaffold-ts,
        check-scaffold,
        remote-preview,
        open-app,
        check-remote-preview,
      ]
```

V1 step types are `scaffold`, `login`, `provision`, `deploy`, `pythonEnvironment`,
`localEnvironment`, `playgroundEnvironment`, `localUserEnvironment`, `projectEnvironment`, `removeWorkspaceFile`,
`workflowVersion`, `configureTypeSpecAction`, `addDaSkill`, `share`, `target`, `open`, and `checks`.
`scaffold` accepts `template` and `answers`; `login`, `provision`, and `target` accept their
same-named operation input. `deploy` has no semantic input, although current validation ignores an
authored `with` object. `pythonEnvironment` requires exactly one input, `with.interpreter`, the
label the Python extension's interpreter picker shows for the interpreter the case selects.
`localEnvironment` accepts a `with` mapping of environment variable names to values, each added to
the `envs` mapping that the project's local lifecycle writes into its runtime environment file,
which is `.localConfigs` for Node projects and `.env` for Python projects.
`playgroundEnvironment` accepts the same closed mapping shape but adds each variable to the `envs`
mapping in `m365agents.playground.yml` that writes `.localConfigs.playground`. It exists for
Playground launches, which do not consume the local lifecycle's `.localConfigs` output.
`localUserEnvironment` accepts the same closed mapping shape but replaces an existing variable in
`env/.env.local.user`, so a profile-owned local provision can resolve the value before it writes
runtime configuration. It accepts no authored path and never creates a missing variable.
`projectEnvironment.with.variables` updates existing entries in `env/.env.dev`.
A container script verifies each saved value without printing it. The exit status,
not the rendering of a success line in a terminal, gates the next step.
`removeWorkspaceFile` requires exactly one input, `with.path`, and deletes that project-relative
file after the post-scaffold file check has proven it exists. It exists so a case can observe a
later operation recreating a file the template ships, which cannot be observed while the scaffolded
copy is still on disk.
`configureTypeSpecAction` with `action: github-issues` opens a new
integrated terminal and types one compiler-owned command that targets the generated project's
absolute path. The command requires the disabled GitHub issues declarations to occur exactly once
in `src/agent/main.tsp`, enables only those declarations without relying on line numbers, re-reads
the file to verify the enabled form, and prints a unique success marker only after verification.
The component waits for that marker and closes the terminal before continuing. It does not use a
CodeAgent that can reinterpret the command. The two GitHub OAuth variants use the pinned source
and only `github-oauth-with-reference-id` inserts `@authReferenceId("\${{OAUTH2_CONFIGURATION_ID}}")`
before the OAuth model. The backslash belongs in TypeSpec source so the decorator receives a
literal toolkit placeholder, not an interpolated TypeSpec expression.
Any unsupported action, extra authored field, missing source, or
ambiguous source fails instead of modifying the workspace.
`open` requires `with.kind` and
`with.destination`; the current template, target profile, and those two values select a compatible
adapter. The profile already identifies the host surface, so `open` does not repeat Teams or
Copilot as authored input. A future Playground target adapter can follow the same rule.

For a checked `da/no-action` project, `addDaCapability` also accepts
`capability: webSearch`. `searchType: url` requires one credential-free HTTPS `url`;
`searchType: all` permits no URL. Both modes use the current Add Capability prompts
and a guarded manifest selection and confirmation. A second Web Search operation
in the same case includes the existing-manifest overwrite confirmation. These are
explicit modes, not runtime fallback branches inferred from a missing recording.

`pythonEnvironment` is the one operation a Python case authors that a TypeScript or JavaScript case
does not. A Python scaffold writes a `src/requirements.txt` it never installs, and every launch
profile the Python templates author starts the app from the workspace interpreter, so a case that
launches a Python project without first creating its virtual environment starts an app whose
dependencies are missing. The operation runs `Python: Create Environment...`, filters the
environment-type picker to `Venv`, filters the interpreter picker to the authored label, confirms
the `Select dependencies to install` prompt with every dependency checked, and by default waits on
the notification raised when the environment is selected. With `readiness: installedRequirements`
it checks the project's virtual environment against the selected requirements and runs `pip check`
instead, without opening the notification center or installing anything itself.

A `checks` definition requires a `with` array. The check immediately following `scaffold` must
contain at least one `file` assertion; current validation permits a later `checks` definition to be
empty. Each assertion selects its adapter and required runtime state by `type`; there is no
separate check context field:

- `file` uses the generated workspace and requires a successful preceding `scaffold`. It requires
  one workspace-relative `path` and a non-empty `expect` object. `expect.exists` accepts a boolean;
  `expect.contains` and `expect.notContains` are non-empty lists of literal substrings. At least one
  expectation is required, content expectations imply `exists: true`, and `exists: false` cannot be
  combined with either content expectation.
- `browser` requires a preceding `target` and asserts one visible element by its accessible `role`
  and `name`. It does not expose coordinates, selectors, screenshots, or free-form source tags.
- `page` uses the page the current target opened and requires `page-ready` state. A preceding `open`
  with `destination: page` establishes that state. It requires a non-empty `expect.contains` list of
  literal visible substrings and emits one assertion per item in authored order. It names visible
  content only; page URLs, frames, and reload mechanics belong to the open adapter.
- `chat` uses the current target's chat adapter and requires `chat-ready` state. A preceding `open`
  establishes that state for the current Teams or Copilot profile. `allowAction: true` is supported
  only by the Copilot adapter after a capability-producing message; it accepts exactly one recorded
  consent prompt before response assertions. When `expect` is present, one or more of
  `expect.replied`, `expect.validResponse`, `expect.contains`, or `expect.notContains` is required, and content
  expectations imply `replied: true`. Omitting `expect` sends the message and asserts nothing about
  the reply, which lets a following assertion observe the surface the message produced — for example
  the sign-in button an OAuth-protected plugin raises instead of an answer.

Assertions execute in their authored array order. A `checks` definition may combine assertion
types only when every assertion's required runtime state exists at that position in the case. The
closed schema rejects `checks.on` and unknown assertion types.

Existence-only checks do not read file contents. For content checks, file content is decoded as
UTF-8 and matched as authored without trimming or case folding. Every
`contains` value must occur; every `notContains` value must be absent. Invalid UTF-8, a missing file,
or a failed content assertion fails the check. Absolute paths and paths escaping the generated
workspace are rejected before execution. Diagnostics identify the path and failed expectation but
never include the file contents.

Referenced definitions execute exactly in each case's authored order and may repeat. The compiler
validates operation preconditions rather than silently reordering them: every case references
exactly one `scaffold`; it must be immediately followed by a `checks` definition containing at
least one `file` assertion; other workspace-dependent steps require that pair to succeed; ARM
provision requires a preceding Azure login; a target requires every compatible login and lifecycle
operation declared by its launch profile; and `chat` assertions require a successful
preceding `target`. An `open` requires that target and must appear before any assertion whose
required state it establishes. A `chat` assertion is rejected unless the preceding sequence has
reached `chat-ready`.

`target` is one authored F5 operation that selects and starts its declared launch profile. The
current adapters support the remote profiles `Launch Remote in Teams (Chrome)`,
`Launch Remote (Chrome)`, `Preview in Copilot (Chrome)`, and
`(Preview) Launch Remote in Copilot (Chrome)`, and the local debug profiles
`Debug in Teams (Chrome)`, `(Preview) Debug in Copilot (Chrome)`, and
`Debug in Microsoft 365 Agents Playground`; any
other exact title fails until a deterministic adapter is added. The
authored `profile` is the exact case-sensitive `name` shown in the F5 picker after template rendering;
it is not a compiler-defined semantic ID. For example, the TypeScript Weather template authors
`Launch Remote in Teams (Chrome)` while the Python templates author the same remote Teams launch
as `Launch Remote (Chrome)`.
A selected profile's `preLaunchTask` may validate prerequisites, create local debug state, start the
tunnel, provision and deploy locally, and start the application. Those profile-owned tasks are not
duplicated as case step references. A profile without lifecycle prelaunch tasks instead requires the
explicit preceding lifecycle definitions, such as `provision` or `deploy`, required by its semantic
adapter.

`open` is a separate convergent operation over the current target. `kind` identifies whether the
surface activates an `app` or an `agent`; `destination` identifies whether success must produce
`chat-ready` or `page-ready`. A target profile registers one activation adapter per destination it
can reach, because one launch title serves more than one scaffold package: `Debug in Teams (Chrome)`
opens a conversation for a bot and a tab page for a tab, and only the case knows which of the two it
scaffolded. The compiler selects a compatible adapter for one supported,
deterministic entry state, then verifies the requested destination state. An unsupported state,
including direct Teams Open, an already-active Teams experience, Copilot agent selection, or a
permission prompt, fails adapter resolution until an isolated recording proves its transition.
UI labels, selectors, transient actions, and the difference between DA and CEA surfaces remain in
the selected open adapter rather than in case YAML.

For example, a case can reference the same chat-check definition twice after one target/open
sequence without exposing its recorded UI operations:

```yaml
steps:
  open-app:
    type: open
    with: { kind: app, destination: chat }
  check-weather:
    type: checks
    with:
      - type: chat
        send: What is the weather in Seattle?
        expect: { replied: true, contains: [Seattle] }

cases:
  - id: weather-two-turn
    scenarioId: SCN-TEAMS-WEATHER-REMOTE-PREVIEW
    steps:
      - scaffold-ts
      - check-scaffold
      - remote-preview
      - open-app
      - check-weather
      - check-weather
```

The current Copilot target definition is:

```yaml
remote-preview-da:
  type: target
  with:
    profile: "Preview in Copilot (Chrome)"
    profileSelection: second
```

`profileSelection` is the authored position of the intended profile after filtering. Every target
declares `first` or `second`; the compiler does not derive that position from the scaffold template.

An explicit open definition declares the semantic object and desired destination, not the current
UI action:

```yaml
open-agent:
  type: open
  with:
    kind: agent
    destination: chat
```

Every scaffold definition in one source file must declare the same `template`. Its `answers` list
should explicitly include the complete selector path before the selected template's create questions.
For `weather-agent`, the list starts with `projectType: custom-engine-agent-type` and
`customEngineAgent: weather-agent`, which emit `New Project` → `Custom Engine Agent` and
`App Features Using Microsoft 365 Agents SDK` → `Weather Agent`. V1 does not reverse-resolve a
selector path from `template`; the authored selector answers are the source of execution order.

Authored `answers` are an ordered list of stable question keys, UI types, and values. The
optional `type` defaults to `singleSelect`; the V1 closed set is `singleSelect`, `multiSelect`, and
`text`. A single-select requires one option ID, a multi-select requires the literal `all`, and text
accepts a literal, `${{env:NAME}}`, `${{var:app_name}}`, or
`${{secret:NAME}}`. The authored type must equal the semantic adapter's supported type after
applying the default. Unsupported types and value shapes are errors. The compiler consumes entries
exactly in authored order and resolves each question key to its canonical `en-US` visible title and
each option ID to its visible label. Every valid authored entry represents one prompted question
and emits one logical answer expansion. The compiler does not load or maintain a second per-template
question graph, infer omitted questions, or reorder answers.

For a declarative agent that starts with a new API, the `apiAuth` question supports the stable
option IDs `none`, `api-key`, `microsoft-entra`, and `oauth`, resolving them to the visible labels
`None`, `API Key`, `Microsoft Entra`, and `OAuth` respectively.

For `da/mcp-server`, cases explicitly author the observed conditional path: `authType: oauth` is
followed by `mcp-da-client-id`, `mcp-da-client-secret`, and optional `mcp-da-scopes`, while
`authType: entra-sso` is followed only by `mcp-da-client-id`; `none` has no credential follow-up.
Prior authored answers may select a visible-label variant, such as the Entra client ID prompt.
Password follow-ups such as `mcp-da-client-secret` require a secret expression.

Prior authored answers may also select a prompt shape. One question key can reach a single prompt on
one path and a picker followed by an input box on another, because the toolkit composes the second
shape from one `singleFileOrText` question rather than from two questions. `apiSpecLocation` is that
case: the declarative-agent action flow answers `openApiSpecType` first and then reaches a plain
input box, while the Teams Agent with Data custom API flow reaches a prompt that lists
`Enter OpenAPI Document URL` beside the workspace files and opens its input box only after that item
is chosen. Both remain one authored answer, because the case names one value and the prompts carry
one title; the expansion the compiler emits is what differs.

V1 semantic adapters and component assertions use an `en-US` locale snapshot, so execution requires
the VScUse runner and product UI to use `en-US`. This compiler does not configure or enforce the
runner locale. Unknown or duplicate question keys and unknown option IDs fail compilation.
Runtime-discovered values without a deterministic component remain unsupported; in particular,
local MCP server IDs are unsupported until a test-owned interaction exists. The compiler does not
use the template ID to discover, insert, validate, or reorder selector answers, so selector-path
completeness is verified by generated UI assertions at execution time. Password questions require
a secret expression; their literal values are invalid.

`language` is an authored question key when the template supports multiple languages; the compiler
emits it as `Programming Language` and resolves IDs such as `typescript` to labels such as
`TypeScript`. Application name and project location are also authored answers, using the `appName`
and `workspaceFolder` question keys. Current cases use `workspaceFolder: default` and
`${{var:app_name:vscuse_app_#####}}` for `appName`, which initializes the reusable `app_name`
variable. The initializer default must be one segment containing only letters, digits, `_`, `-`,
or `#`. External/non-v4 selector routes are unsupported in V1.

## UI Component Directory Contract

Reusable VScUse templates are organized by the VS Code UI surface they automate rather than by
the product operation that consumes them:

```text
components/
  authentication/
    browser/
      m365-sign-in.json.tpl
    azure/
      sign-in.json.tpl
    m365/
      sign-in.json.tpl
  browser/
    assert-element.json.tpl
    assert-ready.json.tpl
    chat/
      assert-contains.json.tpl
      assert-not-contains.json.tpl
      assert-replied.json.tpl
    copilot/
      allow-action.json.tpl
      send-message.json.tpl
    playground/
      send-message.json.tpl
    teams/
      add-and-open-app.json.tpl
      send-message.json.tpl
  command-palette/
    execute-command.json.tpl
  checks/
    workspace-file.json.tpl
  dialog/
    click-primary-action.json.tpl
  initialization/
    assert-toolkit-view-settled.json.tpl
    close-welcome-overlay.json.tpl
  notifications/
    assert-contains.json.tpl
  quick-input/
    click-option.json.tpl
    confirm-option.json.tpl
    filter-option.json.tpl
    multi-select.json.tpl
    single-select.json.tpl
    text.json.tpl
```

Product operations compose these generic UI components through compiler-owned adapters. Component
paths, low-level tools, command titles, assertions, and interaction details never enter semantic
case YAML.

## Browser Component Contract

Browser components implement `open` and `chat` adapters without exposing host controls in semantic
case YAML. Open components converge one deterministic entry state to the requested readiness
state. Chat components start from `chat-ready`, submit one message through the current host, and
apply host-neutral assertions to the resulting assistant response. V1 includes:

| Operation | Host surface | Entry state          | Component file                               | Converged state      |
| --------- | ------------ | -------------------- | -------------------------------------------- | -------------------- |
| `open`    | Any          | Already ready        | `assert-ready.json.tpl`                      | Adapter-owned        |
| `open`    | Teams        | Teams page           | `teams/trust-local-tab-certificate.json.tpl` | Teams page           |
| `open`    | Teams        | App details popup    | `teams/add-and-open-app.json.tpl`            | Adapter-owned        |
| `open`    | Teams        | Local access prompt  | `teams/allow-local-device-access.json.tpl`   | Teams app tab        |
| `chat`    | Teams        | `chat-ready`         | `teams/send-message.json.tpl`                | `message-submitted`  |
| `chat`    | Copilot      | `chat-ready`         | `copilot/send-message.json.tpl`              | `message-submitted`  |
| `chat`    | Copilot      | Consent prompt       | `copilot/allow-action.json.tpl`              | Consent dismissed    |
| `chat`    | Playground   | `chat-ready`         | `playground/send-message.json.tpl`           | `message-submitted`  |
| `browser` | Any          | Target ready         | `assert-element.json.tpl`                    | Element visible      |
| `page`    | Any          | `page-ready`         | `page/assert-contains.json.tpl`              | `page-ready`         |
| `chat`    | Any          | `message-submitted`  | `chat/assert-replied.json.tpl`               | `assistant-response` |
| `chat`    | Any          | `assistant-response` | `chat/assert-contains.json.tpl`              | `assistant-response` |
| `chat`    | Any          | `assistant-response` | `chat/assert-not-contains.json.tpl`          | `assistant-response` |

`assert-ready.json.tpl` emits only the adapter's semantic readiness assertion. The Teams app details
component asserts that the popup shows its primary action button, clicks that control, asserts that
the dialog it opened shows its Open control, clicks Open, then asserts the converged subject its
adapter supplies. The generic adapter accepts `readySubject`; the Teams adapter accepts
`convergedSubject`, because the transition is the same for every profile that reaches it while what
it converges on is not: a bot or message extension opens into the app's conversation and a tab opens
into the app's tab page.

That closing assertion names what the app opened into rather than the target's
app-details subject. The target asserts that page as the entry state this component consumes, and
the two clicks between them leave it, so a subject that already held
before the transition reports nothing about whether the transition happened. The recording this
component comes from closes the same transition by asserting the app's name is on screen, which the
conversation heading carries alongside the message box that distinguishes it from the page the
component started on.

A local Teams tab needs two extra components around the shared add-and-open transition. Its local lifecycle sets
`TAB_ENDPOINT` to `https://localhost:3978` and the manifest points the static tab at
`${{TAB_ENDPOINT}}/tabs/home`, so the frame Teams opens loads from a self-signed origin Chrome has
never been told to trust and stays blank. `teams/trust-local-tab-certificate.json.tpl` opens that
origin in a separate browser tab, accepts the interstitial, and returns to the Teams tab before the
app is added, so the frame renders on its first load. Trusting the origin afterwards leaves a frame
that has already failed, and the only way back is the app's own reload command, which races the
browser permission prompt Teams raises on the same page. After the app opens,
`teams/allow-local-device-access.json.tpl` asserts that `teams.cloud.microsoft` is asking to access
other apps and services on the device, clicks its Allow button, and asserts that the prompt closes
before page content is checked. The components own the URL and screenshot-recorded controls; a case
authors only `destination: page`. The remote profiles emit neither component, because a provisioned
tab is served from a public endpoint with a valid certificate and does not access the local device.

Neither of the component's first two assertions names a caption. Teams captions the popup's primary
action `Add` for an account that has not installed the app and `Open` for one that has, and titles
the dialog that follows accordingly, so a run that met the second state failed an assertion written
for the first. Both states run the same two clicks against the same two controls, and which one
a run meets is account state the case does not own, so the claims are about the controls the clicks
need rather than about what Teams writes on them.

Both of those clicks resolve their target with the runner's `ocr:true` tag, name every caption the
control can carry, and declare no visual preconditions. A caption that changes changes the control's
width and therefore its centre, so a coordinate recorded against one caption is a coordinate
recorded against the wrong button, and a hash captured over one caption never matches the other.
The recorded coordinate stays as the seed the runner overwrites, and the assertion that precedes
each click is what waits for its target. `groups/group__debug_in_teams_remote.json` records this
same transition the same way, and its seeds are the ones this component carries.

For a newly scaffolded app in local Teams chat, `open.with.entryState: fresh-local-app`
selects a separate first-install recording. The target's own details must offer **Add**.
Before opening the app, require a foreground installation confirmation for that local app,
not merely an `Open` somewhere in the Store. Use the Open button and its two local visual
regions from `groups/group__debug_in_teams_local.json` rather than a screen-wide OCR match
or the full-window hash. An installed app offering only Open, an error, or a remaining
details page is not a successful fresh installation. Other entry states keep their adapters.

A target profile's `readySubject` names the app by the unique prefix the case authored, as
"an app whose name starts with `${{var:app_name}}`", and tolerates whatever the product appends.
Readiness only has to establish that the app on screen is the one this case scaffolded. Manifests
compose their name as `{{appName}}${{APP_NAME_SUFFIX}}`, but not every template appends that suffix
and the previewed environment decides its value, so a subject that spells out the fully composed
name fails on naming detail rather than on readiness. The post-scaffold file checks already assert
that composition exactly, against the manifest itself rather than against a screenshot, so the
prefix claim loses no coverage. Both readiness components take a complete sentence and append only
a full stop, so a subject reads identically wherever a profile is used.

An adapter template is linear and owns exactly one entry state. It must not use an "Add or Open"
assertion followed by an Add-only sequence, optional steps, or runtime fallback clicks. A test
profile using the fresh-app adapter must guarantee a unique, not-yet-installed app identity. Direct
Open, Teams channel or meeting placement, and Copilot agent selection require their own recorded
components before their entry states can be supported. Each recording must
isolate one entry state, include every required interaction, and finish with an assertion proving
the converged adapter state. Semantic case YAML names the `kind`, `destination`, and, for the
local first-install recording, its `entryState`; it does not author browser actions.

All Copilot Chrome targets inspect the agent's details after browser sign-in, before the
mandatory chat-ready assertion. The button must name the packaged agent or
belong unambiguously to its card. A page title does not identify a nested
recommendation's generic **Open**, and a search field is not a message
composer. The check can click **Add** and then **Open** at most once each;
neither action is required or treated as proof of chat readiness. The message
and reply checks remain unchanged. Full-page Copilot plugin/agent details views
may carry a generic landmark `aria-label` on `<main>`, nest `[role="main"]`
inside `<main>`, mount zero-size portal dialog shells, wrap **Add**/**Open** in
an action-bar container separate from the heading, or render details-section
headings (`Description`, `Permissions`, etc.) at the same heading level as the
agent title; the helper handles these layouts while still rejecting conflicting
agent headings, competing peer agent titles, and nested recommendation cards.
When no action is taken before the polling deadline, it prints only safe
structural status tokens (never DOM text, URLs, or secrets). These targets run Add/Open as `agent: script`
with `tool: python`, passing the debug port and built manifest path to the checked-in
`components/browser/copilot/add-if-offered.py` as separate string arguments.
The three hand-recorded Chrome-to-Copilot chat flows use the same helper after
sign-in and before interacting with chat. Ristorante configures only the selected
sample Chrome launch for loopback debugging and uses its own packaged manifest.
In the Regular DA recording, the active chat must identify the generated agent in its heading
or composer, not just in the navigation rail. Focus the `Message` composer before typing and
verify that it contains the unsent question before pressing Enter. A generic chat screenshot
does not identify the recipient.
The MCP template's remote Chrome preview uses port `9223` and the `dev` manifest,
not the `9225` port of the TypeSpec and API plugin remote profiles with the same title.
While the document has no body the helper waits; unrelated SVG controls are not
click targets. An inspection failure reports the CDP error code or the JavaScript
exception type and location, without logging page content, URLs or browser stacks.

After sign-in, Copilot can drop the preview target and land on its empty `/home`
page. Before any Add/Open or message, the helper may reopen the same Toolkit
preview once, only from that idle Chat/Cowork home surface. The current project's
`M365_TITLE_ID` for the built manifest's environment and the Toolkit launch log
must agree on the exact scoped URL. Never construct a substitute for a missing
or incorrect launch. A retry must reach the intended agent, not generic chat.
This does not retry a message, click consent, or replace the readiness check.

Each host `send-message.json.tpl` accepts `instanceSuffix` and `message`. It asserts the host's
message input, clicks the recorded input control, types the message, and presses Enter exactly once.
Microsoft 365 Copilot serves the previewed agent page in more than one variant, one carrying the
agent's own name in the composer placeholder and one leaving the generic `Message Copilot`
placeholder with the agent named above the composer, so the Copilot assertion reads the composer and
the page's agent name separately rather than reading either through the placeholder text, and its
click names only the `Message` composer. It does not assert response content. For one `chat` check,
the compiler emits the current host's send component, the Copilot `allow-action` component when
`allowAction: true`, then
`assert-replied` whenever `replied: true` or a content expectation implies it, followed by one
`assert-contains` per `contains` item and one `assert-not-contains` per `notContains` item.
The `validResponse: true` expectation also implies `assert-replied` and appends an
`assert-valid-response` assertion after the content checks.
The consent component asserts the deterministic Allow prompt, clicks its recorded control, and asserts
that the Allow button is gone. It names the button rather than the prompt because an OAuth-protected
action replaces the Allow card with a second consent card offering `Sign in to <service>` and
`Cancel`. Items preserve their authored list order; the two lists execute in
`contains`, then `notContains` order. This keeps variable-length expectations in compiler
composition rather than adding loops, optional branches, or complete caller-supplied descriptions
to a template.

For General Teams Agent in Teams, the reply link below the latest question is a
recorded target. Use its small and medium local hashes, not a full-screen hash or
OCR relocation: OCR can match the digit `1` in the browser toolbar instead of
`1 reply`. The preceding assertion ties the link to the sent question; only a
completed, non-empty assistant turn in the opened thread satisfies the reply check.

For the prepared remote-MCP authentication fixtures, `connectOAuth: true` instead
requires the recorded `Sign in to <app>` card. This is not capability consent:
it does not accept `Allow` as an equivalent entry state. Static OAuth proceeds
through its configured Entra authorization endpoint. DCR additionally requires
the facade's `Authorize an MCP client` page and explicit `Allow this client`
consent before the upstream Entra redirect. The existing completed-response and
tool-invocation assertions remain mandatory for a live success claim; popup
closure or consent alone is not token/MCP evidence. SSO does not use this adapter,
and neither adapter can substitute credentials or another authentication mode.

The dedicated DCR facade explicitly requests Entra's account picker. After
facade consent, select the signed-in account from the fixture's M365 profile,
never an arbitrary first account or another tenant. Before any OAuth chat-result
assertion, require the owned Copilot agent to be active again with no external
authentication popup in front. An account-picker page is not an assistant reply.

Copilot then asks to connect the authenticated service for this and future
requests. Accept that distinct `Allow` capability-consent card only after OAuth
returns. Reuse the ordinary capability-consent component at this later position;
do not treat Sign in and Allow as equivalent states. SSO retains its ordinary
first-use capability consent without entering the OAuth connection adapter.

Before running the exact MCP preparation command, clear the scaffold's VS Code
notifications using the existing command-palette adapter. A notification may
cover the run ID in otherwise successful terminal output; do not weaken the
current-run ready assertion to accept a covered or missing ID.

The remote-MCP authentication checks request only the asserted fields from each
actual tool result: `tenant_id`, `auth_method`, and `client_id` for `whoami`, and
`canary`, `auth_flow`, `probe_id`, and `server_time` for the probe. The latter
two fields are generated by each real server invocation rather than quoted from
the tool description. For OAuth, including DCR update, request the three identity
fields as plain text, one quoted JSON key/value pair per line, so Copilot does
not put the last field inside a scrollable code block.
Do not include expected tenant/client/canary values in those user messages;
preserve the independent invocation and exact result assertions.

The invocation assertion accepts returned tool-specific result data in the
current completed Copilot response, including ordinary inline JSON. It does not
require a separate execution card, citation, trace, or debugger panel.
`-developer on` does not guarantee that upstream displays debugger information;
its absence must not fail these tests. A tool description, user prompt, refusal,
loading state, or promise to call without a returned result is insufficient.
The following field/value assertions remain independent and mandatory.

These UI cases do not install runtime observers, require server-side audit
collectors, or open extra witness tabs. Registration and authentication mode
isolation remain covered separately; result assertions do not replace that
coverage or infer static OAuth versus DCR from the probe label alone.

The MCP identity result requires a non-empty `client_id`, not a specific
Microsoft broker or downstream JWT caller GUID. `MCP_AUTH_EXPECTED_JWT_CLIENT_ID`
is neither exported by the profile nor required by the plan. The fixed tenant,
Entra user authentication, canary, and arithmetic checks remain exact.
`MCP_AUTH_RUN_ID` is different: the exact preparation script generates a new UUID
inside the test and persists it in both the project's environment and ownership
record. The ready line displays the current project and generated UUID after
successful preparation. Neither the profile nor the plan requires an external
run ID, so vscuse's startup validation must not list it as a required variable.
It is not an OAuth client, registration, JWT claim or remote-tool response.
Never configure a shared constant run ID or infer authentication mode from it.

Teardown compares the ownership record with the run ID persisted by that
project's setup. An explicitly provided run ID remains an additional boundary:
a different ID skips the resources rather than falling back to the project ID.
Absent or mismatched ownership never delegates generic cleanup. The selected
MCP mode also protects direct shared-identity cleanup before any run ID exists.

CI reads `M365_TENANT_ID`, `DA_MCP_OAUTH_CLIENTID`,
`DA_MCP_ENTRA_SSO_CLIENTID`, and `MCP_AUTH_ENDPOINT` from GitHub Variables.
Passwords, the static OAuth client secret, and the optional
`ENTRA_SSO_REGISTRATION_ID` remain Secrets. The three managed MCP cases use the
configured Copilot-enabled atk08 account, not the generic random account pool.

The environment-backed profile adapter prepares mode-scoped runner and Docker
configuration before vscuse starts. Static OAuth derives the fixture's
`api://<client-id>/access_as_user` scope from its validated resource client ID;
neither `DA_MCP_OAUTH_SCOPE` nor a separately maintained scope is required.
Only SSO reads the optional registration ID. Absent-ID creation still requires
the mini-owned manifest and identity metadata so existing configuration is
preserved; missing prerequisites fail explicitly. CI does not depend on local
consumer/credential files or the ignored environment setup script.

The prepared CI configuration preserves the caller's template routing and
product-default feature flags. Only the local launcher selects local templates.
CI publishes its scoped runtime values through `GITHUB_ENV`, masks sensitive
values, clears foreign authentication state, and selects the prepared config
only after successful MCP preparation. Non-MCP cases retain their generic
configuration and random-account path.

The Playground message component is not reachable until a compatible target adapter can produce
`chat-ready`; that future adapter may reuse `assert-ready.json.tpl`. The recorded Copilot remote
target converges to an already-active agent chat, so `open` for `kind: agent` and
`destination: chat` emits no step. The target has already asserted this profile's readiness subject
with nothing in between, and repeating that assertion cannot fail unless the target's own assertion
already failed. The operation still declares the destination and kind the case chats in, which
compilation rejects when the profile cannot reach them. The recorded Copilot message-input click
belongs to `send-message`, not `open`. The `allow-action` adapter is limited
to the deterministic consent state reached after a capability-producing Copilot message; it is not
a generic permission fallback.

Every Copilot click resolves its target with the runner's `ocr:true` tag rather than the recorded
coordinate alone, and carries no visual preconditions. Everything inside the Copilot conversation
column is laid out relative to that column, and the column moves with the window width and with
whether the left navigation rail is expanded. The recordings these components were derived from
entered Copilot through the full chat surface with the rail expanded, while a previewed agent opens
on its own scoped page with the rail collapsed, which puts the Allow button more than a hundred
pixels to the left of where it was recorded. The recorded coordinate stays as the seed the runner
overwrites, and the assertion that precedes each click is what waits for its target. This follows
the recordings themselves: the Copilot consent click was recorded with `ocr:true`, and
`groups/group__debug_in_teams_remote.json` drops the hashes of a control whose surrounding screen
varies rather than pinning one of its variants.

Microsoft 365 sidebar authentication keeps its account-input and account-picker entry states
separate. The account-input, `Use another account`, and Next clicks resolve their targets with
`ocr:true`, keep their recorded coordinates as seeds, and carry no visual preconditions. Semantic
assertions wait for each click's page and control, and focused-input assertions guard account and
password entry instead of full-page hashes. This preserves credential and page-transition checks
when the sign-in card moves or Chrome displays a passkey suggestion; it does not add a browser
foreground workaround to the separate Copilot authentication component.

## Case Initialization Component Contract

Every generated plan begins with exactly one compiler-owned initialization component from
`packages/tests/vscuse/vscode-test-cases/components/initialization/close-welcome-overlay.json.tpl`.
It asserts that the startup "Welcome to VS Code" sign-in overlay and its Close button are visible,
closes that overlay using the recorded visual interaction, then asserts that the overlay is absent
and the VS Code workbench is ready. These generated steps run before the first authored case step
and are not represented in `case.steps`.

The component has no semantic parameters; it accepts only the common `instanceSuffix`. It owns its
recorded click coordinates and visual preconditions as one replaceable interaction unit; a VS Code
layout change requires re-recording the component rather than changing semantic case YAML. V1
requires a fresh runner session with the startup overlay visible and fails initialization when that
precondition is not met. The component does not close the underlying Welcome/Get Started editor or
any project editor.

The scaffold recipe uses a second initialization component,
`initialization/assert-toolkit-view-settled.json.tpl`. It also has no semantic parameters and emits
a single assertion that the toolkit view is open in the side bar and an editor tab labeled Welcome
showing the Build a Declarative Agent walkthrough is open in the editor area. It owns no
coordinates. The scaffold recipe emits it after the toolkit-view focus command, because that editor
can still open after the command returns.

Both assertions name the tab by the label VS Code paints on it. Activating the toolkit opens a VS
Code walkthrough, and VS Code renders every walkthrough inside a tab labeled `Welcome`, so no tab is
ever labeled Get Started; the toolkit does contribute a `Get Started` link under HELP AND FEEDBACK
in its own side bar, which is a different element an assertion naming Get Started can be satisfied
by. Naming the walkthrough heading as well separates the toolkit's Welcome tab from the built-in
Get Started with VS Code walkthrough, which VS Code renders in a tab with the same label.

The scaffold recipe then uses a third initialization component,
`initialization/close-get-started-editor.json.tpl`, between that assertion and the create command.
It asserts that the Welcome tab is the active editor tab, closes it with `Ctrl+W`, and asserts
that no editor tab remains open. It has
no semantic parameters and owns no coordinates. The toolkit sets `ignoreFocusOut` on every quick
pick it opens, so a scaffold quick pick that loses keyboard focus stays on screen instead of
dismissing itself. The Welcome editor reclaims focus while the create command is opening its
first quick pick, which leaves that quick pick visible but deaf: its prompt assertion passes and the
filter keystrokes reach the editor instead. Closing the editor removes the competing focus target
rather than racing it. The component's own opening assertion is what makes the close deterministic.
`Ctrl+W` closes the active editor and closes the window when no editor is open, so the settled
assertion that precedes the component is not enough on its own: it claims the Welcome editor is
visible, not that it is the tab `Ctrl+W` will act on.

The scaffold recipe ends with a fourth initialization component,
`initialization/assert-project-window-ready.json.tpl`, which asserts that the Preview README.md
editor tab is open. It has no semantic parameters and owns no coordinates. Submitting the last
scaffold answer starts project creation, which reopens the workspace in a new window whose extension
host starts the toolkit again. Every later operation drives toolkit-contributed UI, and the toolkit
registers that UI only once activation sets `fx-extension.isTeamsFx`, so an operation that runs
before activation finishes addresses commands and views that do not exist yet. Nothing else in the
reopened window proves activation: the post-scaffold file checks read the workspace directly, and a
command that registers after the Command Palette has already filtered does not appear in the filtered
list. The toolkit opens that README preview only for a freshly created project and only after
activation, so waiting for it converts the race into a bounded wait.

## Command Palette Component Contract

Any compiler-owned recipe that executes a visible VS Code command uses
`packages/tests/vscuse/vscode-test-cases/components/command-palette/execute-command.json.tpl`.
The component opens the Command Palette with `F1`, asserts that the palette is active,
types the exact canonical `en-US` command title, asserts that the highlighted command under the
input box is the titled one, then confirms it with Enter. The template receives the canonical
`commandTitle` and the command-selection assertion subject. It contains no product command,
scaffold, lifecycle, or business question IDs.

Before typing, the first assertion requires the `>` in the empty Command Palette to distinguish
it from other quick picks. By default the second assertion requires both the full `>` query
and the exact highlighted result title. The sole exception is the **Add Configurations to Support
Actions with Authentication in Declarative Agent** command: on this screen the start of the query
can scroll out of view and the result itself can end in an ellipsis. Verify the highlighted
result by its title or its catalog-unique `Microsoft 365 Agents: Add Configurations to Support Actions`
prefix with no conflicting visible text. The next assertion independently requires the
`Import Manifest File` prompt. All other commands retain the original two checks.

The second assertion names the highlighted command, and names neither a result count nor a
position. Both of those describe how VS Code ranks its own fuzzy matches, which the toolkit does
not control. The palette lists more than one command for an exact title, because VS Code appends a
`similar commands` section and the toolkit ships titles that share a prefix, so filtering by
`Microsoft 365 Agents: Create New Agent/App` also lists
`Microsoft 365 Agents Toolkit: Focus on Microsoft 365 Agents Toolkit View` beneath it. Their order
is a ranking decision, and it moves once a command enters the palette's recently used list. What
the component needs before pressing Enter is that Enter runs the intended command, and Enter runs
the highlighted command wherever it sits in the list, so that is the one property the assertion
states. An assertion that quoted a count or a position would fail on a correct screen; this one
fails only when Enter would run something else.

The scaffold recipe instantiates this component twice after case initialization and before
the first scaffold quick-input component. It first executes
`Microsoft 365 Agents Toolkit: Focus on Microsoft 365 Agents Toolkit View`, because activating the
toolkit opens its Welcome editor, which keeps keyboard focus and swallows the text typed into
the first scaffold quick pick; focusing the toolkit view parks focus on a tree view instead. It
waits for the toolkit view to settle through the initialization component described above, then
executes `Microsoft 365 Agents: Create New Agent/App`. Both titles are resolved by the compiler's
command adapter; the compiler does not use a TreeView coordinate or provide a TreeView fallback. The
first emitted quick-input assertion verifies that command execution reached the expected first
scaffold question. A command-specific result assertion remains the responsibility of the following
recipe component because the generic command component cannot know the invoked command's result
surface.

## Lifecycle Component Composition Contract

`provision`, `deploy`, and `target` are compiler-owned recipes composed from UI-surface components;
they are not monolithic component templates. Every visible command, including
`Notifications: Show Notifications` and `Debug: Select and Start Debugging`, is executed through
`command-palette/execute-command.json.tpl` and therefore uses F1. Compiler-owned semantic adapters
map stable operation inputs to canonical command titles, prompt titles, option labels, compatible
entry states, and resulting states.

The current evidence-backed recipe shapes are:

| Operation   | Component sequence                                                                                                                                        | Result state                   |
| ----------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------ |
| `provision` | Show Notifications; execute Provision; emit supported ARM, API-key, or OAuth prompts when authored; use the matching confirmation adapter; assert success | `provisioned`                  |
| `deploy`    | Show Notifications; execute Deploy; confirm the deploy consent dialog; assert success                                                                     | `deployed`                     |
| `target`    | Execute Select and Start Debugging; select the exact authored profile; assert the adapter-produced target readiness                                       | Profile-owned target readiness |

`dialog/click-primary-action.json.tpl` accepts `dialogTitle` and `actionLabel`, asserts the
recorded dialog entry state, then presses Enter to activate the asserted primary action. It is the
only confirmation component, because every lifecycle and authentication consent the toolkit raises
is a `showMessage(..., modal)` call: the Provision, Deploy, API-key, and OAuth confirmations all
render as modal dialogs whose only on-screen text is the composed message and its buttons.
`dialogTitle` therefore carries that message and never the operation name. The component gates its
Enter on no image hash, because the dialog renders over whatever the scaffolded template left on
screen and that background differs per template. A different dialog layout or focus state requires a
separate recorded adapter.

A lifecycle recipe opens the notification center with the canonical Notifications command through
`execute-command.json.tpl` before it executes the operation's own command. Deploy then uses
`notifications/assert-lifecycle-completed.json.tpl`: require the literal deploy success text,
no active Deploy progress, and no failure or cancellation for that operation. A provision success
while Deploy is still running is not deployment completion. Provision retains its existing
notification adapter, including the current-operation guard for DCR updates.
Before triggering Deploy, capture the existing Toolkit log offsets. After confirmation, a fixed
Python helper requires a new `Executing deploy` record followed by that log's execution summary
and exact `Lifecycle stage deploy was executed successfully.` result. Old summaries, provision
success and an unfinished command cannot satisfy this check. Missing or rotated logs and failed
deploy summaries fail explicitly. The helper waits at most 900 seconds before the visual assertion;
it neither changes deployment behavior nor verifies application-worker readiness.
VS Code closes the Command Palette as
soon as the window loses focus, and a running lifecycle operation opens browser windows of its own,
so a palette round trip placed after the trigger races the operation it is meant to observe. The
Azure lifecycle adapters retain their 900-second retry window; timeout is not semantic YAML input. A recipe
with a terminal continuation prompt, such as `Ok to proceed? (y)`, remains unsupported until a
terminal-specific adapter records that entry and converged state.

A target recipe ends before Teams Add/Open, Copilot selection, or chat activity. A preceding
`login:m365` obtains and stores credentials; the Copilot target adapter uses those credentials for
browser M365 sign-in after launch. Provision owns API-key, bearer-token, and OAuth registration
credential prompts and emits each prompt exactly once; target never replays them after profile
selection. Semantic activation remains in `open`, and chat activity remains in `checks`. Existing
recorded debug groups that combine these concerns are evidence sources only and cannot be reused
wholesale as target adapters. A target that launches directly into a ready surface may reuse
`browser/assert-ready.json.tpl`; otherwise the following authored `open` resolves a separate adapter.

## Successful Basic Declarative-Agent Sharing

The basic DA sharing migration preserves an existing product workflow, not a product behavior
change. A checked `da/no-action` project must first sign in to Microsoft 365 and complete Provision.
It then grants access to the environment-backed recipient, revokes that same recipient, and grants
access to all tenant users. Azure login is not a prerequisite for this M365-only workflow.

Positive `share` definitions require an explicit `operation: grant` or `operation: revoke`.
Grants accept `scope: users` with one environment-backed `email`, or `scope: tenant` without
`email`. Revocation accepts only `scope: users` and the same recipient previously granted in the
case. Missing Provision/login, downgraded workflow state, unknown fields, unsupported templates,
literal/secret-backed emails, invalid scopes/operations, and out-of-order removal fail compilation.
The existing unsupported-workflow recipe remains unchanged and is not replacement coverage for
these successful sharing transitions.

Reuse guarded keyboard components for the Share command and each prompt. The first Share command
owns the fresh-palette entry state already used by the legacy recipe; subsequent Share invocations
own the highlighted MRU Share entry. Never use an unconditional row index or a runtime fallback.
Before each operation, clear prior notifications and open the notification center. Require the exact
localized success message, including the authored email for grant/revoke, rather than a generic
notification or absence of errors.

Grant/revoke messages receive an email array in the product's `util.format` call, so the expected
single-recipient text includes `[ 'email' ]`, not a flattened email string. Quote the expected
literal in the assertion to separate message punctuation from assertion prose. Long notifications
may be collapsed and ellipsized: first wait for the operation-specific success prefix and show the
notification center. Use an OCR-backed click on that message, assert that the matching notification
is focused, and expand it with Right before checking the complete message and recipient. Never
assume the target is the first notification: the timed Toolkit survey can appear above it.
Grant/revoke components retain their genuine recorded click seeds and captured `dhash` values in
`component.recording`; runtime visual preconditions are empty because notification positions vary,
and `ocr:true` resolves the target from its message. The focused-target guard protects against an
incorrect OCR/fallback click. Do not suppress the survey, accept a truncated email, or extend a
timeout to conceal a mismatched message.

The manual case retains work item 31339288 and uses `${{env:M365_ACCOUNT_ADMIN_ACCOUNT}}` as
the recipient, as the original recording did. All sharing applies only to the project created by
that case; the tenant-wide grant is intentional coverage, not an unrelated tenant policy change.
Once the generated replacement exists, remove the legacy recording and report the actual
CY261104 execution outcome separately from migration status.

| ID      | Runtime | Purpose                | Gate | Harness                      | Given / When / Then                                                                                                                                                                                                                                                                                                                                                    |
| ------- | ------- | ---------------------- | ---- | ---------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-208 | L1      | scenario/compatibility | PR   | semantic compiler            | A checked, M365-signed-in and provisioned no-action DA compiles the ordered user grant, same-user revoke and tenant grant with guarded keyboard prompts and exact success notifications. Unsupported inputs, missing prerequisites and invalid removal state fail before output; the first and subsequent Share commands preserve their distinct palette entry states. |
| VCB-209 | L1      | compatibility          | PR   | semantic compiler/filesystem | The independent generated basic-share case preserves work item 31339288 and replaces Feature__Share_Basic_DA.json without Azure login. The checked-in unsupported-workflow Share plan remains byte-for-byte unchanged and retains its separate negative coverage.                                                                                                      |

## Legacy Share Compatibility Contract

`workflowVersion` and `share` preserve the user-facing compatibility contract from
`DA_Error_Message_of_Legacy_Projects.json` without preserving its extension-installation mechanism.
The compiler-owned workflow mutation changes only the top-level `version` in `m365agents.yml`, from
the current scaffolded value to `v1.9`, and verifies the result before returning control to the UI.
It does not install an old extension, restart extension hosts, or claim that a project generated by
one particular historical extension release remains byte-for-byte reproducible.

The `share` recipe requires a preceding Microsoft 365 login and the downgraded workflow state. It
opens the notification center, executes the canonical Share command through the Command Palette,
selects `Share access`, selects `Share to specified users(s) or user group`, submits the authored
environment-backed email, and asserts the complete unsupported-workflow-version notification. All
quick inputs use their existing coordinate-free components. Because the version gate runs before
package and remote-service access, the case does not provision and does not call the sharing service.

## Account Sign-In Component Contract

Azure and Microsoft 365 sign-in recipes first execute
`View: Show Microsoft 365 Agents Toolkit` through
`command-palette/execute-command.json.tpl`. Scaffolding reopens the workspace in a new window whose
side bar defaults to the Explorer, so the toolkit view container that owns the ACCOUNTS section is
not showing, and the readiness assertion at the end of each adapter reads the signed-in account from
that section, which is the first view the container renders.

The recipes show the container rather than focus the ACCOUNTS view, and they never filter the
palette for `Microsoft 365 Agents: Accounts`. VS Code generates
`Microsoft 365 Agents Toolkit: Focus on Accounts View` from the ACCOUNTS view, and every word of the
account command's title is also a word of that generated title in the same order, so no filter text
lists one without the other. Which of the two the palette highlights is decided by VS Code, and it
moves with the palette's recently used list. Showing the container is also the title case
initialization would resolve, because VS Code generates one show command per container regardless of
`fx-extension.isTeamsFx`, while the focus commands exist only for the views that context key allows.

The container reveals the ACCOUNTS section, whose entries carry their own labels, so each adapter
asserts the label it is about to click and clicks the entry rather than a palette result. The side
bar truncates a label wider than its column, so the Microsoft 365 entry is asserted by the prefix
that stays on screen at the default window size rather than by its full label. The recipe
instantiates exactly one deterministic adapter:

| Account         | Adapter                                           | Entry state                                  | Converged state               |
| --------------- | ------------------------------------------------- | -------------------------------------------- | ----------------------------- |
| Azure           | `authentication/azure/sign-in`                    | ACCOUNTS section visible, browser signed out | Azure account visible         |
| M365            | `authentication/m365/sign-in`                     | ACCOUNTS section visible, browser signed out | Microsoft 365 account visible |
| M365, returning | `authentication/m365/sign-in-from-account-picker` | ACCOUNTS section visible, account picker due | Microsoft 365 account visible |

Both adapters accept `accountName` and `accountPassword` in addition to `instanceSuffix`.
`accountName` must be an environment expression and `accountPassword` must be a secret expression;
literal credentials fail compilation. Templates use these values only for browser input and the
non-secret account-name readiness assertion. Password values never appear in descriptions,
assertions, tags, or diagnostics.

Returning Microsoft 365 sign-in dismisses Chrome's passkey autocomplete suggestion
with Escape after typing the account, before verifying the account and requesting
password sign-in. The verification requires the intended account, the Next button, and no
visible `Use passkey from another device` suggestion. Otherwise Enter can select
that suggestion instead of submitting the account form. A fixed browser helper
submits only the verified account's Microsoft sign-in form. If Microsoft selects
its primary security-key method, the helper cancels that uncompleted request and
selects `Use my password` only when Microsoft explicitly offers it. It uses the
existing Chrome debugging endpoint and the same authentication tab; it never
enters credentials, enrolls a method, or skips a required challenge. Password focus and final
account verification remain mandatory; this does not dismiss an authentication
challenge or bypass an MFA requirement.

Every adapter ends the same way: it closes the browser window and reads the account name from the
ACCOUNTS section it started from. No adapter opens the account menu to verify, because that menu is
a quick pick that would swallow the keystrokes the next operation types, and it shows nothing the
ACCOUNTS section does not already show. The assertion accepts the name cut short by a trailing
ellipsis, because the side bar tree elides a label the container's window is too narrow to hold and
the accounts these cases sign in with are longer than that.

That readiness assertion carries a longer retry window than the default. Closing the browser only
ends the identity endpoint's part of the sign-in: the toolkit then exchanges the authorization code
for its own tokens, and until that finishes the ACCOUNTS section shows a spinner reading
`Microsoft 365: Signing in...` rather than the account name. The exchange runs against a remote
service from inside the runner's container, so its duration is not bounded by anything the plan
controls, and the retried assertion is the only wait the adapter has.

The compatible test profile guarantees that both Toolkit accounts are signed out when a case starts,
so the first sign-in of a case reaches the recorded account-input form. It guarantees nothing about
the sign-ins that follow it. Every Toolkit sign-in goes through the same Microsoft identity endpoint
in the same browser profile, so once one sign-in has completed the next one lands on the Pick an
account page listing the account the earlier one left behind. That is a different page rather than
the same page with an extra step: the email field is not where the first page put it, and Next moves
too, so it gets its own adapter rather than an optional step or a runtime fallback. Compilation
knows which entry state applies because it knows how many logins the case has already compiled. An
account whose adapter has no recording for the picker entry state fails with
`VCB_ACCOUNT_PICKER_UNSUPPORTED` instead of compiling the signed-out recording into a window that
will not show it.

The adapters are separate because their deterministic recordings are not equivalent. Azure has
additional VS Code Sign in and Allow prompts, while the Microsoft 365 path has a developer sandbox
Sign in prompt; their browser coordinates and visual preconditions also differ. They share the F1
account-menu component but do not parameterize coordinates, dhash values, optional steps, or runtime
branches into one sign-in template.

## Quick Input Component Contract

Scaffold answer interactions are reusable VScUse JSON templates under
`packages/tests/vscuse/vscode-test-cases/components/quick-input/`:

| Adapter use                        | Component file            | Parameters supplied by the compiler               |
| ---------------------------------- | ------------------------- | ------------------------------------------------- |
| Filtered `singleSelect`            | `single-select.json.tpl`  | Canonical question title and option label         |
| Recipe-owned recorded-click option | `click-option.json.tpl`   | Question, option, coordinates, and preconditions  |
| Focused `singleSelect` option      | `confirm-option.json.tpl` | Question, option, and preconditions               |
| `multiSelect`                      | `multi-select.json.tpl`   | Canonical question title                          |
| `text`                             | `text.json.tpl`           | Canonical question title and authored input value |
| Recipe-owned filtered option       | `filter-option.json.tpl`  | Canonical option label                            |

The authored answer types are `singleSelect`, `multiSelect`, and `text`. The semantic adapter
starts with `answers[].type`, then may select a `confirm-option` component for a supported
single-select value that the toolkit already focuses. Lifecycle confirmation, recipe-owned option
filtering, and recipe-owned recorded clicks are selected by operation adapters and are not authored
answer types. Components do not name business questions, template IDs, or option IDs. The compiler
resolves semantic IDs before instantiation and JSON-escapes every parameter. Each template has a
top-level `component` declaration and a `steps` array of current-format VScUse step fragments.
`component` declares
`version`, a fixed `id`, its surface or answer type, and its `parameters`; it is removed after
instantiation.

Every prompted answer component begins with an `assertion` step whose description requires the
canonical `en-US` question title to be visible in the active prompt. A component that picks from a
list then asserts, in a second step of its own, that the prompt has finished loading and lists at
least one selectable option. The toolkit renders a prompt's frame before its options: while the
option set is being loaded the prompt already carries its final title and the input box reads
`Loading options...`, so the title assertion alone passes over a list that no keystroke can act on
yet. Keeping the wait in its own step is what makes it a wait: a retried assertion step reports the
difference between a prompt that is still loading and a prompt that loaded the wrong thing, which a
single compound sentence cannot. Its retry window is longer than the default, because the option set
behind an Azure subscription, resource group, region, or fetched OpenAPI description arrives over the
network.

The assertion places no option relative to the input box. The earlier wording required an option
`below its input box`, and a multi-select whose one option had loaded was reported as having none:
the reader placed that option above the input box and read the `0 Selected` and `OK` controls that
sit directly under the box as the whole of what the prompt lists. A multi-select assertion identifies
an option row by its text label beside a square selection control and states that the selection-count
badge does not report the number of available options. Where a prompt draws its rows is not a
toolkit-owned invariant, and the wait needs only the option set, so the claim is about loading and
about a selectable option existing.

A single-select then filters by canonical option label, asserts that the filtered option is visible
and selectable, and only then confirms it. The option assertion intentionally runs after filtering:
a valid option in a long or virtualized list may not be visible before input.

A multi-select moves focus from the prompt's input box to its select-all checkbox with `Shift+Tab`,
checks every option with `Space`, returns focus to the input box with `Tab`, and confirms the
prompt. `Enter` does not confirm the prompt while the select-all checkbox holds focus, so the
component closes the detour it opened before it confirms. It neither filters the list nor steps
through it, so no keystroke depends on an option's position.

No step asserts that the options are checked. The prompt draws its placeholder text on the same row
as the select-all checkbox, directly above the option rows, so a reader of the screen cannot tell
that row from an option row, and the assertion that tried reported the checked select-all control as
an unchecked-neighbour option. The claim was unverifiable for a second reason: it ranges over every
option, and a list that scrolls does not show every option at once. The wait step before `Shift+Tab`
keeps the keystrokes meaningful on their own, since it is what guarantees the list has options at
all. A `multiSelect` answer is
therefore the literal `all`: the option set a prompt renders comes from the resource that the
earlier answers pointed at, such as an OpenAPI description behind an authored URL, so a case file
cannot name an individual option without asserting something the toolkit does not own. Compiler-generated assertion
descriptions contain resolved titles or labels but never authored answer values or secrets.

A dynamic complete JSON value uses `{{json:<name>}}`; the compiler replaces it with the JSON
serialization of one declared parameter. Dynamic content inside a JSON string uses
`{{text:<name>}}`; the compiler replaces it with the JSON-escaped string content of one declared
string parameter, without adding surrounding quotes. The compiler then parses the instantiated
document as strict JSON. Unknown placeholder kinds, non-string `text` values, and undeclared,
missing, extra, or unused parameters are errors.

Every component declares `instanceSuffix`, matching `^[a-z0-9][a-z0-9_-]{0,63}$`. Step IDs and
dependencies are authored directly in the template as fixed strings ending in
`{{text:instanceSuffix}}`; callers cannot supply individual IDs. Every rendered step ID must be
unique within the output plan, so an invalid suffix or collision fails compilation before writing
output.

Assertion descriptions are also authored directly in the template. Fixed assertions are complete
JSON strings; variable assertions embed only declared semantic parameters through `text`
placeholders. Templates do not accept complete assertion descriptions from callers, and the
compiler has no assertion-specific rendering model. Compiler-owned plan metadata, screenshots,
visual preconditions, and execution order are not template parameters. Generated plans contain no
timestamps. Existing VScUse
`${{env:...}}`, `${{secret:...}}`, and `${{var:...}}` expressions remain opaque text and are
preserved verbatim.

The initial component set intentionally excludes folder, file, password, and other controls.
Password questions use `text`; the semantic adapter separately requires a secret expression and
ensures diagnostics never expose its value.

The semantic adapter owns one closed ARM prompt sequence:
`targetResourceGroupName`, `newResourceGroupName`, and
`newResourceGroupLocation`. A `provision` step containing `with.arm` selects that sequence, requires
a preceding Azure login, requires every supported key, and uses the recorded Provision confirmation
component. The sequence has no subscription prompt, because the harness makes the subscription
question unreachable. The runner exports `AZURE_SUBSCRIPTION_ID` into the container, the toolkit
loads `.env.<env>` with the process environment taking priority over the file, and it asks for a
subscription only when that placeholder is still unresolved. The exported value resolves it on every
run, so the toolkit applies the exported subscription directly and never opens the picker. The
picker is also unanswerable from a subscription ID: its items carry the subscription name as their
label and no description or detail, so the ID the environment holds never renders and can never
match a filter. A bare `provision` emits only environment selection and notification verification.
Environment selection is shared by `provision` and `deploy`, because the toolkit resolves the
environment in the middleware that wraps every lifecycle command. It is therefore emitted before any
operation-owned prompt, and it is emitted unless the step declares `with.environment: none`, which
records that the project exposes a single selectable environment so the toolkit auto-selects it.
A project exposes one environment when it scaffolds only `.env.dev`, and also when its manifest
declares a custom engine agent rather than a declarative agent, because only declarative agents
offer the local environment alongside the remote ones. `deploy` accepts no other input. V1
supports `with.oauth` only for `da/api-plugin-from-existing-api`; it emits the recorded client ID
and client secret prompts plus confirmation. `clientId` requires `${{env:NAME}}` and `clientSecret`
requires `${{secret:NAME}}`. Other templates reject `with.oauth` as redundant input.

The compiler passes validated expressions through to the existing VScUse resolver. The authored
`appName` answer initializes `app_name` once, and later operations reuse it throughout one plan.
Environment and secret names resolve at execution time; the compiler validates required expression
syntax but never reads their values.

## Semantic Adapter Contract

There is no checked-in per-template catalog or registry. Files under `cases/` are the only authored
template and scenario definitions. The semantic compiler owns stable operation adapters for
command titles, supported account providers, question/option labels, lifecycle interactions,
launch-title behavior, and compatible open/check components. These adapters are selected from the
semantic IDs and exact visible profile titles already authored in each case; they are not indexed
by template and do not duplicate a template question path.

Low-level pointer tools, hashes, and visual guards remain in reusable `components/`. A semantic ID
or launch title without a compatible adapter fails compilation. Adding support therefore changes
the operation adapter or adds a component, but never creates a second YAML definition of the case's
template, answers, conditions, or execution sequence.

## Flow

```mermaid
flowchart LR
  YAML[Single-template case YAML] --> Parse[Parse structural schema]
  Parse --> Ordered[Consume authored steps and answers in order]
  Ordered --> Validate[Validate semantic IDs, values, and operation state]
  Validate --> Adapt[Resolve operation adapters]
  Components[UI-surface component templates] --> Adapt
  Initialize[Instantiate case initialization] --> Adapt
  Adapt --> Emit[Emit one VScUse JSON plan per case]
  Emit --> Execute[vscuse execute]
```

1. Parse the YAML with closed root, case, and semantic step-definition objects; unknown fields at
   those levels and template declarations outside a scaffold definition are errors. Check and
   provision adapters close their nested inputs; other nested closure has the limits described
   above.
2. Validate unique atomic step definitions, require all scaffold definitions to name one template,
   then resolve every case step reference by exact name and require exactly one scaffold reference.
3. Consume each scaffold definition's `answers` list exactly in authored order. Validate supported
   question keys, option IDs, authored UI types, value shapes, duplicate keys, and secret
   expressions, then resolve canonical `en-US` titles and labels through the semantic adapter. V1
   never discovers, completes, validates as a template-specific path, or reorders answers from the
   template ID.
4. Validate each case's resolved step sequence and build an ordered semantic-step IR without
   reordering or deduplicating references.
5. Resolve accounts, exact launch titles, open/check adapters, ARM input, and lifecycle operations
   through compiler-owned operation adapters. Authored open kind and destination select a compatible
   component for the current target state.
6. Preserve the required non-empty `scenarioId` in generated metadata. Document lookup and
   active/superseded identity validation are not implemented in V1.
7. Compose each plan by instantiating case initialization once, the compiler-owned create command
   once before the scaffold answers, and quick-input components in resolved answer order. Then
   append the remaining authored operations through their compatible recipes.
8. Preflight generated output paths across all input files and reject collisions before writing.
   Then emit current VscUse JSON, reusing existing `${{var:...}}`, `${{env:...}}`, and
   `${{secret:...}}` expressions. Generated JSON is a build artifact, not a second checked-in
   source of truth.

Setup reads immediate `.yml` and `.yaml` files from `vscode-test-cases/cases/` in deterministic
filename order and writes generated plans into the existing `vscode-test-cases/plans/` directory so
current plan discovery and execution require no alternate path. A manifest with a non-JSON
extension owns only files emitted by the compiler. Setup compiles and serializes the complete
candidate set before touching disk, rejects collisions with manually authored plans, prints a
deterministic unified diff for added, changed, and removed generated files, then replaces each
changed file through a sibling temporary file. A non-JSON exclusive lock covers snapshot
revalidation and commit only when output changes. Snapshots include content and file identity. If a
target or the ownership manifest changes after diff reporting, setup preserves that concurrent
content and fails before staging. A target renamed for replacement is revalidated against its
snapshot from the sibling backup, and every new target is installed exclusively. Every installed
target is registered to the transaction immediately after linking and identity-checked again before
commit completes; rollback removes only links still owned by that transaction. Generated filenames
must use the compiler's normalized lowercase alphanumeric-and-hyphen grammar. Compilation,
preflight, or concurrent-change failure leaves plans and the manifest unchanged. If rollback itself
fails, setup preserves the prior content in a sibling backup and reports the recovery condition
rather than deleting the backup. If committed output
cleanup of temporary, backup, or lock files fails, setup returns `VCB_OUTPUT_CLEANUP` without
rolling back committed targets.

From the repository root, regenerate all manifest-owned plans with:

```powershell
pnpm --dir packages/tests run generate:vscuse-cases
```

The command prints the unified diff before mutation. An unchanged run prints
`No generated plan changes.` and performs no writes.

The setup lock coordinates setup processes that follow this protocol; it cannot prevent an
unrelated process from modifying files after the final identity check. Transactional rollback covers
I/O failures observed by the running process, not abrupt process termination. A terminated process
may leave the lock, temporary files, or recoverable backups for manual inspection.

When no compatible semantic adapter or recorded component exists for a question, launch title,
open transition, lifecycle operation, or check, compilation fails. The compiler must not guess
coordinates, omit required prompt guards, or silently choose a nearby component.

## Target, Open, and Check Adapters

- Every `target` selects its exact authored VS Code launch profile and starts it through the same F5
  component. Its semantic adapter declares required preceding operations and resulting readiness
  without implicitly adding or opening an experience.
- An `open` operation resolves a compatible adapter from the current target profile, authored
  `kind` and `destination`, and one deterministic entry state. It performs the semantic activation
  when needed and verifies the requested readiness. A profile registers at most one adapter per
  destination, and a destination it does not register fails resolution.
- The Teams fresh-app adapter handles only Add. Direct Open, already-active Teams
  experiences, Copilot agent selection, and permission prompts require separate recorded adapters;
  until those adapters exist, their entry states fail resolution. Each future adapter must own only
  the transition and confirmation steps reachable from its deterministic entry state. DOM, labels,
  and transient actions never enter case YAML.
- The Agents Playground adapter establishes `chat-ready` from the readiness its target already
  asserted, so its `open` emits no step and only declares the surface the case chats in.
- A `file` assertion selects the workspace-file adapter. It normalizes the authored `path` relative
  to the generated project, rejects absolute paths and traversal, checks existence, then applies
  every `contains` and `notContains` assertion to the UTF-8 content.
- A `chat` check describes only the message and expected visible response. `replied: true` requires
  one completed, non-empty assistant turn. `contains` and `notContains` match that response and imply
  `replied: true`. DOM locations, page URLs, add buttons, and login mechanics belong to adapters.
- Capability use remains a black-box V1 assertion: the authored message requires the capability and
  stable visible result content proves the outcome. Internal tool traces, citations, and action-card
  structure are outside this assertion unless a future dedicated check type defines them.
- A `chat` assertion uses the selected profile's surface adapter and executes at its exact authored
  position after `chat-ready` is reached; checks are never appended implicitly. It sends one
  message, waits for one completed response, then applies its response expectations. A `page`
  assertion executes the same way after `page-ready` is reached and claims only visible content.

## Output and Invariants

- One source file references exactly one template and produces one independently executable plan
  per case; cases may share immutable step definitions but never consume another case's workspace
  or ephemeral resources.
- Generated plan metadata contains four core `key:value` tags: `case_id:<id>`,
  `scenario_id:<id>`, `template_id:<id>`, and `gate:<gate>`. Each authored `featureFlags` entry adds
  one `feature_flag:<NAME>=<value>` tag. Component steps may carry adapter-owned operational tags
  such as `account:m365`; account values and secret names are not emitted as metadata tags.
- Equal repository-relative source path, case YAML, compiler, and component inputs produce
  byte-equivalent plan structure and ordering. `plan_id` is `plan_` plus the first 12 hexadecimal
  characters of SHA-256 over `<source-path>\0<case-id>`. Component instance suffixes use `c` plus
  the first 8 hexadecimal characters of SHA-256 over the case ID, followed by semantic-step
  occurrence and component indexes. Renaming a YAML source therefore changes `plan_id` but does not
  randomize generation.
- `scaffold.with.answers` order is authoritative. Reordering entries changes generated interaction
  order. The compiler does not validate the complete per-template prompt path; incompatible order
  is detected by generated prompt assertions during execution.
- Every case references exactly one scaffold definition; every scaffold definition in the source
  names the same template.
- `open` authors only the stable activation kind (`app` or `agent`) and destination (`chat` or
  `page`), never UI action labels such as `Add`, `Open`, or `Allow`. A case requiring activation
  places it after `target`; dependent checks run only after the requested readiness is established.
- Parser and structural validation collect source-addressed diagnostics before composition. The
  semantic adapter currently fails fast on the first invalid step or case with a stable code and
  redacted message but no YAML path. Setup writes no partial plan output, and diagnostics never echo
  answer values.
- Setup never deletes a plan absent from its generated-plan manifest. An unchanged setup emits an
  empty diff and performs no plan, manifest, or lock writes, including the first setup with no
  candidate plans. Changed setup revalidates its manifest and target snapshots after diff reporting
  and preserves concurrent changes.
- Secrets may appear only as `${{secret:NAME}}`; secret values are never rendered or logged.
- The compiler neither accepts an authored `cleanup` step nor appends teardown operations to a
  generated plan.
- The compiler does not generate a lifecycle Cartesian product. Every case is explicit because a
  case should exist only when a dimension changes visible behavior or a meaningful failure domain.

## Acceptance Criteria

### MCP authentication fixture extension

The independent DCR-update case runs each compiler-owned fixture payload with
`agent: script` / `tool: python`, using a checked-in helper and separate project
directory and base64 payload arguments. The helper executes the fixed payload
without a shell or model-generated code and propagates its exit status.
Preparation, baseline, apply, verification and no-op stages run once, without
step retries or terminal/screenshot completion assertions. Their existing
project/phase/UUID ready output remains diagnostic evidence, not the success
gate. Preserve the three UI Provision operations and all fixture ownership,
file and policy checks, including the upstream 90-read stable-readback budget
and 240-second script timeout. Other MCP
authentication cases retain their existing preparation adapters.

| ID      | Given / When / Then                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-168 | A checked `da/mcp-server` scaffold can configure one matching static-OAuth, DCR, or Entra SSO fixture. Static OAuth uses supplied Entra endpoints, DCR uses facade discovery without static credentials, and only SSO reads its optional registration ID. Wrong modes, repeated preparation and unsupported inputs fail before output.                                                                                                                                                                                                                                                                                                                                                              |
| VCB-169 | Mode-scoped profile preparation validates the expected tenant, keeps credentials out of plans, preserves opaque SSO IDs, and never reads or exports the SSO ID for static OAuth/DCR. SSO reuse adds no AAD updates; absent-ID setup preserves mini-owned URI/callback/preauthorization data and guards the returned new URI before AAD mutation.                                                                                                                                                                                                                                                                                                                                                    |
| VCB-170 | A `toolCalled` chat expectation compiles a visible tool-invocation assertion for that assistant turn in addition to response assertions. Invalid tool names and use on non-chat checks are rejected; a generic assistant reply cannot satisfy the invocation assertion.                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-171 | MCP fixture preparation records a run-bound resource-creation baseline in the generated project. Teardown may delete only supported resources created by that run, never mini-managed AAD/SP/monitoring identities or pre-registered SSO records; malformed ownership fails closed and foreign-run resources are skipped.                                                                                                                                                                                                                                                                                                                                                                           |
| VCB-172 | MCP preparation uses literal keyboard-driven terminal execution, never an LLM code sample. It validates the generated project and authentication wiring before setup, prints a run-unique ready marker only after successful writes and ownership-file close, and requires that marker before any provisioning. Non-zero preparation cannot be counted as success.                                                                                                                                                                                                                                                                                                                                  |
| VCB-178 | A completed Copilot response containing returned tool-specific result data, including inline JSON, satisfies the invocation assertion without a separate execution marker or debugger info. Reject prompts, descriptions, refusals, pending calls and promises without results; retain every expected result assertion.                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-179 | The three independent MCP cases use ordinary chat result assertions without developer-mode commands, runtime audit collectors or witness tabs. Request and check fresh server-generated probe_id and server_time alongside canary and auth_flow without putting expected answers in prompts; preserve registration isolation and product-default feature flags.                                                                                                                                                                                                                                                                                                                                     |
| VCB-180 | Chat nonEmptyFields compiles one value-shape assertion per unique flat field, implies a completed response and rejects invalid lists/names or non-chat use. All MCP modes require a non-empty client_id without exporting or referencing a fixed JWT-caller expectation; preserve exact business-result checks and per-run UUID ownership.                                                                                                                                                                                                                                                                                                                                                          |
| VCB-181 | MCP preparation generates and persists its own UUID without an external MCP_AUTH_RUN_ID dependency. The plan requires a completed project-bound ready line with the generated UUID. Teardown accepts matching project-owned run metadata, rejects absent/mismatched identities and explicit foreign IDs, and keeps shared-identity guards active for MCP modes even before setup succeeds.                                                                                                                                                                                                                                                                                                          |
| VCB-182 | Static OAuth derives its resource scope from the validated client ID; profiles, preparation scripts and plans never require DA_MCP_OAUTH_SCOPE or read an independent scope input. DCR and SSO remain isolated from static credentials and retain their registration flows.                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-183 | Environment-backed MCP CI preparation consumes public Variables and mode-specific Secrets, preserves optional SSO reuse/full creation, rejects missing or mismatched prerequisites, masks sensitive output and produces a scoped host/Docker config without local files or forced template/feature routing. Only managed MCP cases use it; generic cases remain unchanged.                                                                                                                                                                                                                                                                                                                          |
| VCB-184 | An independent DCR update case compiles ordered prepare/baseline/apply/verify/noop fixture stages around three real Provision operations and actual Copilot checks. Only prepare may replace the initial scaffold file check; all stages clear notifications before fixed script execution, then require a successful process exit after the project/phase/UUID-bound fixture completes. Terminal layout and partial output are not completion evidence.                                                                                                                                                                                                                                            |
| VCB-185 | DCR update fixture stages require fresh project ownership, preserve the original configuration reference and environment bytes, read the common OAuth resource and require explicit Dynamic identity. Reject missing/non-Dynamic identity, foreign or failed reads without any mutation-API fallback. The original URL mutation is superseded by the supported policy contract in VCB-191.                                                                                                                                                                                                                                                                                                          |
| VCB-186 | The standalone DCR update case runs with existing licensed-account and real-endpoint inputs only. No initial-endpoint variable, workflow input, hosted mock service or tunnel is required. Preserve mode isolation and the original cases. The original positive URL-update requirement remains unsupported, not counted as coverage by the policy case.                                                                                                                                                                                                                                                                                                                                            |
| VCB-187 | Historical fixed-placeholder preparation established registration acceptance using real discovery metadata, not a hosted mock. The service subsequently rejected URL updates; VCB-191 supersedes this preparation for the positive case. Historical registration success is not a successful URL-update claim.                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-189 | Prepared DCR OAuth connections send the original tool request again once after returning to Copilot, before capability consent and result checks. The sign-in-triggering turn may finish with null while authentication is in progress; it is not the post-connection result. Preserve consent, invocation and exact business-result checks; do not treat null or a callback error as success.                                                                                                                                                                                                                                                                                                      |
| VCB-190 | Prepared static OAuth connections also resend the unchanged first tool request exactly once after the verified return to Copilot and before capability consent and tool/result checks. Preserve the same authentication and business assertions. Do not introduce DCR facade consent or resend SSO requests.                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-191 | The independent DCR update positive case registers the real endpoint with personal accounts explicitly disabled, then adds only an ID-preserving includePersonalMicrosoftAccounts:true update. Require persisted Enterprise-to-Enterprise, Consumer readback, unchanged registration/URL/reference/environment/plugin/local-MCP bytes and unrelated policy, then repeat Provision and invoke real tools. Bound retries only for stale account-policy readback; HTTP/authentication/malformed/foreign/unrelated changes fail immediately. A prior verified checkpoint is required for repeat verification. URL-update rejection remains separate negative coverage, not a successful URL transition. |
| VCB-173 | A prepared static-OAuth/DCR MCP chat check with `connectOAuth: true` emits the recorded Sign in interaction after sending and before tool/result assertions. Only DCR emits the facade's explicit dynamic-client consent. Reject unsupported hosts, unprepared/SSO modes, non-true values and a duplicate `allowAction` setting. Preserve ordinary capability-consent behavior and all real tool-result requirements.                                                                                                                                                                                                                                                                               |
| VCB-177 | Remote-MCP authentication messages request only asserted identity/probe fields from the actual tools, without leaking expected tenant, client, canary or arithmetic answers into prompts. Preserve all three explicit invocation checks and all exact expected result values.                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-176 | Clear scaffold notifications before native-terminal MCP preparation so a successful current-run ready marker cannot be covered by the creation toast. Retain the full run-ID proof and fail-closed preparation gate; do not accept a bare marker as success.                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-175 | OAuth connection accepts Copilot's first-use Allow card only after returning from authentication; SSO retains ordinary capability consent without the OAuth adapter. Emit one capability-consent sequence per first tool request, before all tool/result checks, and neutralize return-time hover UI without introducing coordinates or bypassing state guards.                                                                                                                                                                                                                                                                                                                                     |
| VCB-174 | After DCR facade consent, select the expected signed-in M365 account from the real Entra account picker. Before OAuth result checks, require the owned Copilot agent to be active again, not an external login/picker page. Do not add this OAuth connection sequence to SSO or weaken tool-invocation assertions.                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-192 | Failed scripted DCR stages retain their nonzero exit status and display a compact root-cause line, not a trailing Python CalledProcessError that hides it. Unchanged-file and policy failures identify only the changed field/key, never credential values, full environment contents or hashes. No ready marker is emitted on failure and no invariant is relaxed.                                                                                                                                                                                                                                                                                                                                 |
| VCB-193 | The SSO first readonly whoami request may retry once for a temporary agent/connection initialization failure, but must not retry sign-in or permission errors, invent results or skip capability consent. Preserve all three actual tool-invocation and exact business-result checks; OAuth prompts and flows are unchanged.                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-194 | Independent DCR Provision completion requires the correct current action count (6/6 initially, 7/7 after adding dcr/update), no active Provision progress, and no failure/cancellation notification. An older success while the next run is still at 3/7 is not completion. Preserve real readback, repeat verification and all tool assertions.                                                                                                                                                                                                                                                                                                                                                    |
| VCB-196 | DCR policy readback allows at most 90 reads, with two seconds between reads, and requires three consecutive matching account-policy snapshots before verification succeeds. Check identity, URLs and unrelated policy on every read; authentication, HTTP, malformed or foreign state fails immediately. Missing persistence still fails without a ready marker or checkpoint.                                                                                                                                                                                                                                                                                                                      |
| VCB-197 | Repeat/no-op DCR readback also uses the measured bounded consistency budget and three consecutive matching snapshots; a single stale replica must not reject a stable update. A matching prior verified checkpoint is required before this polling, and unchanged identity/URL/file/policy guards remain mandatory.                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-199 | The independent policy case appends its sparse dcr/update after all original app-package update/publication actions, preserving their order and the original registration. The desired account policy is the final lifecycle state; readback and repeat still require real persisted values and unchanged references.                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-200 | Remote MCP probe and addition prompts allow at most one retry for temporary connected-tool unavailability, never for sign-in/permission errors. Preserve actual-result-only, fresh probe, arithmetic and tool-invocation assertions, and do not supply expected answers or accept a refusal as success.                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-201 | The independent DCR update case increments the Teams app manifest patch version before each repeated Provision after the initial shared-scope publication. Require the exact sequence from the scaffolded baseline to the first and second update versions; preserve DCR registration, plugin, local MCP, environment and unrelated policy invariants.                                                                                                                                                                                                                                                                                                                                              |
| VCB-202 | Given `chat.expect.validResponse: true`, compilation requires a completed reply and emits `@assertion agent has valid response.`; other values are rejected. Both the TypeSpec action remote-preview case and the package-action remote-preview case replace their literal `error` exclusion with this expectation. Runtime: L1; Purpose: scenario/compatibility; Gate: PR; Harness: semantic compiler.                                                                                                                                                                                                                                                                                             |
| VCB-203 | Given a `userEnvironment` mutation, clear all VS Code notifications through a prompt-guarded Command Palette sequence after submitting the hidden value and immediately before asserting the unchanged standalone completion marker. Preserve terminal closure and secret handling. Runtime: L1; Purpose: scenario; Gate: PR; Harness: semantic compiler.                                                                                                                                                                                                                                                                                                                                           |

### Existing compilation contract

| ID      | Given / When / Then                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| ------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-01  | Given scaffold definitions naming one template and multiple valid cases, when compiled, then one deterministic current-format JSON plan is emitted per case.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-02  | Given named file-level step definitions and case step references, when compiled, then every case resolves its required ordered list by exact name without inheritance, inline definitions, or overrides.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-03  | Given ordered scaffold answers, compilation emits one supported logical answer expansion per answer in authored order without loading or inferring a second template question path.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-04  | Given a referenced operation requiring Azure or M365 authentication, when compiled, then a compatible preceding `login` definition with explicit type, account, and password is required.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-05  | Given `provision.with.arm`, compilation includes the supported ARM questions and requires every supported ARM input; given `provision.with.oauth` for `da/api-plugin-from-existing-api`, compilation requires environment/secret credential expressions and emits its recorded prompts and confirmation; other templates reject OAuth input.                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-06  | Given an explicit `deploy` definition, when compiled, then its lifecycle recipe is included at that exact position; profile-owned prelaunch deployment remains part of the referenced launch profile.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-07  | Given each authored assertion in a `checks` definition, when compiled, then its type selects the matching adapter and required runtime state, and it executes only at its authored position.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-08  | Given conflicting scaffold templates, an unknown or duplicate question key, or an unknown option ID, account, launch profile, or semantic adapter, compilation fails precisely and writes no plans. Repeating a compatible login definition is allowed.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-09  | Given a literal value for a secret question, when parsed, then it is rejected before plan generation and is absent from diagnostics.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-10  | Given repeated references to one semantic step definition, when compiled, then each occurrence executes in authored order and invalid operation preconditions fail.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-11  | Given a reference resolving to `scaffold`, when compiled, then the next reference must resolve to `checks` containing at least one `file` assertion that runs before later operations.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-12  | Given a scaffold `file` check, execution enforces positive/negative existence and content assertions; `exists: false` with content expectations is rejected without reading or logging file contents.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-13  | Given a case with zero or multiple scaffold references, or a file whose scaffold definitions name different templates, compilation fails before writing any plan.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-14  | Given authored selector answers, compilation preserves their exact order and does not infer, insert, or repair answers from the declared template ID.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-15  | Given a non-empty product/engineering Scenario ID, compilation preserves it in generated metadata without resolving scenario documents in V1.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-16  | Given an option answer, compilation accepts it only when the semantic adapter supports its stable ID, visible label, and deterministic component; unknown runtime values fail atomically.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-17  | Given a conditional answer authored after its dependency, compilation emits it in order and may use prior answer state to select the compatible visible-label adapter.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-18  | Given either currently supported remote target, compilation resolves its exact authored `profile` title to a compatible lifecycle adapter and rejects every unsupported title.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-19  | Given a matched target profile requiring explicit provision, compilation emits a bare `provision` recipe at its authored position and rejects a missing or later provision before writing a plan.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-20  | Given a target requiring activation, an authored `open` resolves a profile-compatible adapter for its `kind`, `destination`, and deterministic entry state, then reaches the requested readiness before dependent checks.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-21  | Given a `chat` check from `chat-ready`, compilation selects the current host's message component, submits the message exactly once, accepts the deterministic Copilot action-consent prompt when `allowAction: true`, requires one completed non-empty response when explicit or implied, then expands each content expectation in deterministic authored order against only that response.                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-22  | Given an answer with no `type`, compilation treats it as `singleSelect`; given an explicit supported type, compilation requires the adapter type and value shape to match and instantiates that UI-type component in authored order.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-23  | Given a prompted scaffold answer, its component first asserts the canonical question title; a single-select filters by label, asserts the filtered option is selectable, then confirms it.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| VCB-24  | Given a fresh runner session, compilation prepends exactly one initialization component that asserts and closes the startup sign-in overlay, verifies workbench readiness, and does not close the Welcome editor.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-25  | Given a scaffold operation, compilation instantiates the generic Command Palette component exactly once after initialization and before its first quick input; it executes the compiler-owned create command without TreeView interaction.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| VCB-26  | Given an `open`, compilation selects one profile-compatible browser adapter for its deterministic entry state; a fresh Teams app follows Add then Open and verifies readiness, while an already-ready target emits no step because its target already asserted the same readiness subject with nothing in between.                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| VCB-28  | Given a component invocation suffix, direct template rendering produces every step ID from a fixed prefix and validated suffix; caller-supplied IDs, invalid suffixes, and collisions within one rendered component fail atomically. Plan-level uniqueness depends on compiler-generated suffixes and is not independently revalidated after composition.                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-29  | Given a component assertion, its description is authored directly as fixed template text plus declared `text` placeholders; complete caller-supplied descriptions and invalid substitutions fail atomically.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-30  | Given Azure or Microsoft 365 sign-in, compilation shows the toolkit side bar, selects the account-specific deterministic adapter, preserves secret isolation, and verifies account readiness.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-31  | Given `provision`, `deploy`, or `target`, compilation composes only compatible UI-surface components in semantic operation order; visible commands use F1, distinct confirmation entry states do not share fallbacks, lifecycle success is asserted, and target excludes semantic activation while allowing profile-owned browser authentication.                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-32  | Given ARM inputs on `provision`, compilation emits the fixed supported ARM prompt sequence, requires Azure login and every supported input, and rejects missing, duplicate, or unsupported inputs before plan output.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-33  | Given setup compilation succeeds for all sources, setup prints the deterministic generated-plan diff and transactionally updates only manifest-owned files in `plans/`; unchanged output performs no writes, compilation errors, manual-plan collisions, or concurrent changes leave prior content unchanged, and a failed rollback preserves a recoverable backup.                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-34  | Given the checked-in case sources and no injected `compileStep`, setup reads no external template contracts and uses the semantic compiler plus component renderer to emit 170 deterministic current-format runnable plans; every operation resolves through a supported adapter, removed manifest-owned cases are deleted, and a second setup reports no generated-plan changes.                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-35  | Given a `multiSelect` answer whose value is the literal `all`, compilation emits one component that focuses the prompt's select-all checkbox, checks every option, and confirms the prompt exactly once; any other value fails before plan output.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| VCB-36  | Given `provision.with.environment: none`, compilation omits environment selection while keeping the remaining provision recipe; omitting the input emits the recorded `dev` selection, and any other value fails before plan output.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-37  | Given any scaffold, compilation focuses the toolkit view through the command component after initialization, waits for the toolkit Welcome editor to finish loading, and only then executes the create command, so no editor can hold keyboard focus when the first scaffold quick pick opens.                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-38  | Given a `chat` check without `expect`, compilation sends the message and emits no response assertion, so a following assertion observes the surface the message produced; an empty `expect` object still fails before plan output.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| VCB-39  | Given `deploy`, compilation emits environment selection under the same contract as `provision`, omits it for `deploy.with.environment: none`, and fails before plan output for any other environment value or any other deploy input.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-40  | Given a lifecycle operation that selects an environment, compilation emits that selection before every operation-owned prompt, matching the toolkit resolving the environment in middleware that wraps the command body.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-41  | Given `scaffold`, compilation closes the toolkit Welcome editor and asserts no editor tab remains open, after the toolkit view has settled and before the create command, so no editor can reclaim keyboard focus from the first scaffold quick pick, which `ignoreFocusOut` would otherwise leave visible but unable to receive its filter keystrokes.                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-42  | Given `login`, compilation shows the toolkit view container before the sign-in adapter runs, so the ACCOUNTS section the adapter clicks and the readiness assertion reads is showing in the window scaffolding opened, whose side bar defaults to the Explorer.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-43  | Given a Copilot target profile, its readiness assertion requires an agent's chat to be open in the main section with a visible message input, proving an agent chat is open without comparing the generated app name, requiring an icon, or requiring a selected state in the compact `Agents` sidebar. Other target surfaces retain their own readiness subjects.                                                                                                                                                                                                                                                                                                                                                                                                   |
| VCB-44  | Given a Copilot `chat` check from `chat-ready`, the message-input assertion requires the open agent chat's message input and the click focuses the recorded `Message` composer without reading its placeholder or comparing an app name, because Microsoft 365 Copilot serves variants that put the agent name in the placeholder and variants that leave the generic `Message Copilot` placeholder.                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-45  | Given `scaffold`, compilation ends the operation by waiting for the README preview the toolkit opens for a freshly created project, so no later operation addresses a toolkit command or view before the reopened window has activated the extension that contributes it.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-46  | Given a `login` that is not the first sign-in of its case, compilation selects the sign-in component whose entry state is the account picker the earlier sign-in leaves behind, and fails when the account has no recorded sign-in for that entry state.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-47  | Given any `login`, the sign-in adapter verifies the account in the ACCOUNTS section right after closing the browser, so no operation that follows starts with an account menu open over the window, and that assertion accepts the account name cut short by a trailing ellipsis, because the side bar tree elides a label the container's window is too narrow to hold.                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-62  | Given any `login`, the account-readiness assertion retries for 180 seconds, because closing the browser leaves the toolkit exchanging tokens with a remote service and the ACCOUNTS section shows `Microsoft 365: Signing in...` until that exchange finishes.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-63  | Given a Copilot `chat` check, every click the compiler emits into the conversation column names its control's on-screen text in the description, is tagged `ocr:true`, and declares no visual preconditions, because Microsoft 365 Copilot places that column relative to its navigation rail, so the recorded coordinates only seed a search for the named control.                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-48  | Both standard Command Palette assertions require the `>` in its input box so another quick pick cannot satisfy them. VCB-226 changes only the post-filter check for the authentication-configuration command.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-49  | Given `scaffold`, the close component asserts that the tab labeled `Welcome` showing the Build a Declarative Agent walkthrough is the active editor tab before pressing `Ctrl+W`, because that shortcut closes the window when no editor is open, the preceding settled assertion only claims the editor is visible, and no tab is ever labeled Get Started.                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-50  | Given a `multiSelect` answer, the emitted component types no filter text, presses no arrow key, and names no selection count, because the prompt lists whatever the resource behind the earlier answers exposes and neither the option set nor its order is a toolkit-owned invariant.                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-51  | Given `provision.with.arm`, the emitted sequence starts at the resource group prompt and rejects an authored `subscriptionId`, because the exported `AZURE_SUBSCRIPTION_ID` resolves the toolkit's subscription placeholder before it can ask, and the picker filters on the subscription name the ID never renders as.                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-52  | Given any executed command, the second Command Palette assertion names the highlighted command and names neither a result count nor a position, because VS Code lists `similar commands` under an exact title match and ranks them itself, while Enter runs the highlighted command wherever it sits in the list.                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-53  | Given `login`, no emitted step selects a result by position, because position is not an invariant the toolkit controls.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-54  | Given `login`, the side bar is opened with `View: Show Microsoft 365 Agents Toolkit`, which is the only toolkit title the sign-in flow filters the palette for.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-55  | Given a `singleSelect` or `multiSelect` answer, the emitted component waits on a retried assertion that the prompt lists at least one option before its first keystroke, because the toolkit renders the prompt's title while its options are still loading and the title assertion alone therefore passes over a list that no keystroke can act on.                                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-56  | Given a `multiSelect` answer, the emitted component returns focus to the prompt's input box with `Tab` after checking the options and before pressing `Enter`, because `Enter` does not confirm the prompt while the select-all checkbox that `Shift+Tab` reached still holds focus.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-57  | Given `login`, the sign-in adapter enters from the ACCOUNTS section of the toolkit side bar and no emitted step filters the Command Palette for `Microsoft 365 Agents: Accounts`, because VS Code generates `Microsoft 365 Agents Toolkit: Focus on Accounts View` from that view and every word of the account command's title is a word of the generated title in the same order, so no filter text lists one without the other.                                                                                                                                                                                                                                                                                                                                   |
| VCB-58  | Given a `multiSelect` answer, no emitted step asserts that the options are checked, because the prompt draws its placeholder on the same row as the select-all checkbox and directly above the option rows, so a reader of the screen cannot tell that row from an option row, and because the claim ranges over every option while a list that scrolls does not show every option at once.                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-59  | Given `provision` or `deploy`, the notification center is opened before the operation's own command runs and no emitted step reopens the Command Palette between that command and the success assertion, because VS Code closes the palette when the window loses focus and a running lifecycle operation opens browser windows of its own.                                                                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-60  | Given a lifecycle confirmation, the emitted component gates its Enter on the dialog assertion alone and on no image hash, because the dialog renders over whatever the scaffolded template left on screen and that background differs per template.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-61  | Given `provision` or `deploy`, the confirmation is the modal-dialog component and its assertion names the message the toolkit composes, `Costs may apply based on usage. Do you want to provision resources in dev environment using listed accounts?` and `Do you want to deploy resources in dev environment?`, because both consents are `showMessage(..., modal)` calls whose only on-screen text is that message and its buttons.                                                                                                                                                                                                                                                                                                                               |
| VCB-64  | Given a `target` whose profile is a local debug profile, the adapter requires no `provision` and no `deploy`, because the profile's own `preLaunchTask` chain runs the local lifecycle before the app starts, so authoring the remote lifecycle commands would create Azure resources the local run never reads.                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| VCB-65  | Given the `Debug in Microsoft 365 Agents Playground` target, the adapter requires no `login` and emits no browser sign-in, because the Playground serves the agent from the local machine and never authenticates the run against Microsoft 365.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| VCB-66  | Given a `chat` check whose target is the Agents Playground, the compiler emits the Playground message adapter, because the Playground renders its own `Type a message...` composer rather than the Teams or Copilot one.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-67  | Given a `pythonEnvironment` operation, the compiler drives `Python: Create Environment...` through the `Venv` environment type, the authored interpreter, and the `Select dependencies to install` prompt, because a Python scaffold ships a `src/requirements.txt` the scaffold itself never installs and every launch profile starts the app from the workspace interpreter.                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-68  | Given a `pythonEnvironment` operation, the interpreter is authored per case rather than fixed by the compiler, because the label the picker shows is the patch version the runner image happens to carry and a compiler-owned literal would break on every image bump.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-69  | Given a `pythonEnvironment` operation, the environment type and interpreter are chosen by filtering the picker on their labels instead of clicking a row, because both pickers list a machine-dependent number of entries and a row's position carries no meaning the recording can pin.                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-70  | Given a `pythonEnvironment` operation with default readiness, open the notification center before asserting the Python extension's environment-selection notification.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-71  | Given the `Launch Remote (Chrome)` target, the adapter reaches the Teams app details page through the same add-and-open transition as `Launch Remote in Teams (Chrome)`, because the Python templates only rename that profile and leave the browser flow it launches unchanged.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| VCB-72  | Given the weather agent bundle, every combination of LLM service and language is authored against both the remote and the local Teams launch, because each language is a separate template package and each launch drives a separate lifecycle, so a combination that is never authored is never covered.                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-73  | Given a weather agent case whose LLM service is OpenAI, a local launch redirects the OpenAI client to an Azure OpenAI v1 endpoint and asserts a chat completion, while a remote launch preserves the legacy fake key, sends its legacy forecast prompt, and asserts the resulting error reply.                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-74  | Given the `(Preview) Launch Remote in Copilot (Chrome)` target, the adapter requires provision and deploy, unlike `Preview in Copilot (Chrome)`, because a custom engine agent answers from a bot the deploy stage publishes while a declarative agent answers from a definition the provision stage uploads.                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-75  | Given a `localEnvironment` operation, each named variable is added to the `envs` mapping that the project's local lifecycle writes into its runtime environment file, because the scaffolded app reads its configuration from that generated file, and writing the variable there scopes it to the authoring case instead of every case sharing the container environment.                                                                                                                                                                                                                                                                                                                                                                                           |
| VCB-76  | Given a `localEnvironment` operation whose variable name or value would not survive a shell assignment unquoted, the compilation fails, because the value is interpolated into a generated shell command and the runner resolves its own placeholders before the shell sees it.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-77  | Given a `provision` or `deploy` operation, its success notification is awaited for longer than a local operation's, because both stages wait on an Azure control plane rather than on the toolkit, and the wait is only ever paid in full when the stage never reports success.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-78  | Given a Chrome target, the launched browser is signed in before its readiness is asserted, because every Chrome launch configuration the templates ship omits `userDataDir` and therefore gets a profile carrying no Microsoft 365 session, and its URL carries the toolkit's account hint, so the browser opens on the password prompt for the account already signed in to Visual Studio Code.                                                                                                                                                                                                                                                                                                                                                                     |
| VCB-79  | Given a Chrome target that signs in from the password prompt, the password input is clicked before the password is typed, because the browser the debug session launches keeps focus in its address bar, so a password typed without that click is entered outside the sign-in form.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-80  | Given a lifecycle operation, the notification center is cleared before the operation starts, because it keeps every notification the run has raised, so the assertion that waits for this operation's success would otherwise read it out of a list that also holds the scaffolding, sign-in, and earlier lifecycle entries.                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-81  | Given a `singleSelect` or `multiSelect` answer, the assertion that waits for the option set places no option relative to the prompt's input box; for a multi-select it identifies option rows by a text label beside a square selection control and distinguishes the selection-count badge from the number of available options, because a loaded option was otherwise reported as absent.                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-82  | Given a Teams target, neither assertion around the app details popup names a caption, because Teams captions the popup's primary action `Add` for an account that has not installed the app and `Open` for one that has, and titles the dialog that follows accordingly, and which of the two a run meets is account state the case does not own.                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-83  | Given a Teams target, both clicks the app details transition makes resolve their target with the runner's `ocr:true` tag, name every caption the control can carry, and declare no visual preconditions, because the caption, and therefore the control's width and position, changes with whether the account has already installed the app, which is what `groups/group__debug_in_teams_remote.json` records for the same two clicks.                                                                                                                                                                                                                                                                                                                              |
| VCB-84  | Given a target, its case must explicitly declare `profileSelection: first` or `profileSelection: second`; compilation uses only that declaration to choose the initially highlighted result or move to and assert the second result before confirming, rejects a missing or profile-incompatible selection, and never infers picker order from the scaffold template.                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-85  | Given existing-API provision with API-key, bearer-token, or OAuth registration credentials, compilation emits those credential prompts and their confirmation exactly once inside `provision`; a later target starts profile-owned browser authentication immediately after profile selection and never replays registration credentials.                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-86  | Given profile-owned Microsoft 365 browser authentication for a Copilot target, compilation never refreshes the browser after confirming `Stay signed in`, preserving the launch deep link that carried the target to the previewed agent.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-87  | Given a Copilot target, compilation zooms the browser out once with `Ctrl+-` immediately after the target readiness assertion, because at the container's viewport width Microsoft 365 Copilot lays its navigation rail over the conversation column and clips the left of the `Message <app name>` composer placeholder, and Chrome scopes a zoom level to the origin that holds it, so a zoom pressed while the browser still sits on the sign-in origin leaves Copilot at its own zoom.                                                                                                                                                                                                                                                                           |
| VCB-88  | Given a `localEnvironment` operation, the emitted step names the variable it sets in its description, refuses a value that resolved to nothing, and re-reads the lifecycle file to confirm the variable is present exactly once carrying that value, because the runner's code agent regenerates the script from this sample rather than replaying it, and a regeneration that dropped the value wrote a valueless `OPENAI_BASE_URL:` key that the step still reported as successful and that surfaced only later, as an `InvalidYamlSchemaError` when the launch profile started.                                                                                                                                                                                   |
| VCB-89  | Given `allowAction: true`, the consent component seeds its OCR-backed click at `(333,327)`, the recorded center of the `Allow` button in the current 1024x768 Copilot action-consent state, then its closing assertion names that button rather than the consent prompt and converges on the consent being dismissed rather than on a pending assistant response, because an OAuth-protected action answers `Allow` with a second consent card carrying `Sign in to <service>` and `Cancel`, so an assertion reading the prompt rather than the button reports a legitimate state as a failure.                                                                                                                                                                      |
| VCB-90  | Given a Teams `open`, the component's closing assertion names the conversation the app opened into rather than repeating the target's app-details subject, because the two clicks between them leave that page, so a subject that holds before the transition cannot report whether the transition happened.                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-91  | Given a `default-bot` or `default-message-extension` scaffold, the authored selector path resolves `Teams Agents and Apps` then `Other Teams Capabilities` then the template-specific Teams capability in order, using the bundled wizard's stable option IDs and visible labels.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-92  | Given the `View Remote App in Teams (Chrome)` target, the adapter requires Azure and Microsoft 365 login plus provision and deploy, then reaches the same Teams app-details entry state and Add/Open transition as the other remote Teams profiles.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-93  | Given the Basic Custom Engine Agent, Simple Bot, and Message Extension bundles, their explicit cases cover every supported language against remote Teams, local Teams, and Agents Playground launches without deriving a lifecycle Cartesian product in the compiler.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-94  | Given a Basic Custom Engine Agent remote Teams case, TypeScript and JavaScript select `Launch Remote in Teams (Chrome)`, while Python selects `Launch Remote (Chrome)`, matching the launch profile authored by each language template.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-95  | Given the General Teams Agent bundle, every LLM service and supported language is authored against remote and local Teams, while every language with Azure OpenAI is authored against Agents Playground and remote and local Copilot, so each retained legacy template scenario has a one-to-one generated replacement.                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-96  | Given the General Teams Agent's `Launch Remote in Copilot (Chrome)` and `Debug in Copilot (Chrome)` targets, both reach the Copilot agent chat readiness state; the remote target requires Azure and Microsoft 365 login plus provision and deploy, while the local target requires only Microsoft 365 login because its prelaunch task owns the local lifecycle.                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-97  | Given a General Teams Agent OpenAI case, a local Teams launch writes `OPENAI_BASE_URL` into the local lifecycle and asserts a chat reply, while a remote Teams launch preserves the legacy fake key and sends its legacy prompt; TypeScript and JavaScript assert the resulting error reply, while Python preserves its send-only contract.                                                                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-98  | Given a General Teams Agent case that targets Copilot, its plan alone declares the `TEAMSFX_CEA_ENABLED=true` test precondition for the launcher to satisfy before the VS Code extension host starts, without changing production configuration precedence; the plan writes no VS Code setting and reloads no window. General Teams Agent cases that target Teams or Agents Playground declare no such flag.                                                                                                                                                                                                                                                                                                                                                         |
| VCB-99  | Given an Agents Playground chat check that expects a reply, the completion assertion names the visible non-empty assistant response, the composer ready for the next user turn, and the absence of a response-generation indicator, without requiring feedback controls that are not visible in every completed response.                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-100 | Given bundle-level and case-level `featureFlags`, each generated plan emits the union of its inherited defaults and its own flags, while sibling cases do not inherit one another's flags; entries remain unique by flag name across both scopes so one plan cannot request conflicting startup environments.                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-101 | Given a selected plan with validated `feature_flag:<NAME>=<VALUE>` tags, preparing its vscuse run copies only those flags into a temporary config's `docker.environment`, preserving the shared config and its existing environment entries.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-102 | Given the ATK vscuse image starts with `TEAMSFX_CEA_ENABLED=true` or `false`, its test-only entrypoint writes the corresponding boolean to `M365AgentsToolkit.enableLaunchAgentForTeamsInCopilot` in the seeded VS Code user settings before the extension host starts; when the flag is absent, it does not change that setting.                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-103 | Given the smoke pipeline dispatches an ATK vscuse image build with a source ref, the image build checks out that ref before building the Docker context, so the image-side test infrastructure and downloaded VSIX come from the same branch; a build without a source ref keeps the workflow's dispatched ref.                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-104 | Given an image build checks out a source ref different from the dispatch ref, its source-ref tag, source-SHA tag, and OCI revision identify that checkout; post-push digest verification rejects a mismatched revision or an image missing the ATK feature-flag entrypoint or synchronization script, preventing stale infrastructure from carrying the requested source identity.                                                                                                                                                                                                                                                                                                                                                                                   |
| VCB-105 | Given a declarative-agent New API scaffold answer selecting API Key, Microsoft Entra, or OAuth authentication by stable option ID, compilation emits the matching current visible label through the existing single-select component, just as it does for None authentication.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-106 | Given a declarative-agent template using the `Debug in Copilot (Chrome)` profile, compilation does not require the General Teams Agent launch feature flag merely because the profile title is shared; the flag remains required when that profile belongs to `custom-copilot-basic`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-107 | Given `localUserEnvironment` with shell-safe non-empty names and values, compilation emits one deterministic workspace mutation per entry that replaces exactly one existing assignment in `env/.env.local.user`, verifies the written value without logging it, and accepts no authored file path; invalid input fails before plan output.                                                                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-108 | Given a Teams Agent with Data scaffold, the authored selector path resolves `Teams Agents and Apps`, then `Teams Agent with Data`, then the customized-source, Azure AI Search, or custom API data source the case names, using the bundled wizard's stable option IDs and the visible labels it renders for them.                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| VCB-109 | Given a scaffold that already answered the Teams Agent with Data source, its `apiSpecLocation` answer first selects `Enter OpenAPI Document URL` in the prompt titled `OpenAPI Document` and only then types the authored URL, because that flow reaches the file-or-URL prompt; a declarative-agent scaffold that answered `openApiSpecType` keeps the single input box.                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-110 | Given a scaffold that already answered the Teams Agent with Data source, its `apiOperations` prompt is titled `Select Operation(s) Teams Can Interact with`, while the declarative-agent action flow keeps `Select Operation(s) Copilot Can Interact with`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| VCB-111 | Given the Teams Agent with Data bundles, each data source authors a local Teams launch for every LLM service and supported language, the customized-source bundle additionally samples one Python OpenAI local Copilot launch, and the Azure AI Search cases write the search credentials and embedding deployment their templates read from the generated runtime environment file but that the scaffold never prompts for.                                                                                                                                                                                                                                                                                                                                         |
| VCB-112 | Given a local environment step, it writes the variable into whichever runtime environment file the project's local lifecycle generates, because Python projects generate `.env` where Node projects generate `.localConfigs`.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-113 | Given a local Teams Agent with Data case on either the OpenAI or Azure OpenAI branch, its chat check asserts a reply that does not contain an error; the OpenAI branch first redirects the client to the Azure OpenAI v1-compatible endpoint and replaces an unsupported hardcoded chat model with `gpt-4o-mini`.                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-114 | Azure AI Search OpenAI success cases use the Azure OpenAI key, redirect `OPENAI_BASE_URL` to the Azure OpenAI v1-compatible endpoint, replace `gpt-3.5-turbo` with `gpt-4o-mini`, and assert an error-free reply. The deferred invalid-key case (VCB-231) uses neither redirect nor model replacement.                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| VCB-115 | Given a Tab scaffold answering `teamsOtherAppType: non-sso-tab`, compilation emits `Teams Agent or App Using Microsoft Teams SDK` → `Other Teams Capabilities` → `Tab` and no language selection, because the Tab package ships one language and the toolkit therefore shows no language prompt.                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| VCB-116 | Given a target profile, it registers at most one activation adapter per destination it can reach, and an authored `open` resolves the adapter matching its `destination` and `kind`; `Debug in Teams (Chrome)` therefore reaches `chat-ready` for a bot and `page-ready` for a tab, while a destination the profile does not register fails resolution.                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-117 | Given a Teams `open`, the add-and-open component's closing assertion is the converged subject its adapter supplies, so the same recorded transition closes on the app's conversation for `destination: chat` and on the app's tab page for `destination: page`, and neither run asserts the app-details page the target already asserted.                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-118 | Given a `Debug in Teams (Chrome)` open with `destination: page`, the adapter accepts the local development certificate at `https://localhost:3978` in a separate browser tab before it adds and opens the app, then allows the `teams.cloud.microsoft` request to access other apps and services on the device before claiming `page-ready`; the remote tab profile emits neither local-only step because its public endpoint carries a valid certificate and does not access the local device.                                                                                                                                                                                                                                                                      |
| VCB-119 | Given a `page` check, compilation requires the preceding sequence to have reached `page-ready`, requires a non-empty `expect.contains` list, and emits one visible-content assertion per item in authored order; a `page` check without a preceding page `open` fails before plan output.                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-120 | Given a `removeWorkspaceFile` operation, compilation emits one workspace mutation that deletes the authored project-relative file and fails when the path is absent, absolute, or escapes the project, so a case can prove that a later local debug recreates a file the template ships.                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-121 | Given a `teams-collaborator-agent` scaffold, the authored selector path resolves `Teams Agents and Apps`, `Teams Collaborator Agent`, then `Azure OpenAI` before the key, endpoint, and deployment name inputs. The VS Code template is TypeScript-only, so the case authors no programming-language answer.                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| VCB-122 | Given the Teams Collaborator Agent bundle, its local Teams case selects `Debug in Teams (Chrome)` and asserts one reply in that personal conversation, where the agent answers without an at-mention.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-123 | Given a TypeSpec declarative-agent scaffold selecting the current TypeSpec option and `configureTypeSpecAction.with.action: github-issues`, compilation emits the recorded TypeSpec selector and a compiler-owned integrated-terminal sequence that types one fixed command targeting the generated project's absolute path, enables only the uniquely matched disabled GitHub issues declarations in `src/agent/main.tsp`, verifies the enabled form without line numbers, waits for a unique success marker, closes the terminal, uses no CodeAgent, and rejects every other action or authored mutation field before plan output.                                                                                                                                 |
| VCB-124 | Given the TypeSpec declarative-agent case provisions its only authored `dev` environment, compilation executes Provision without an environment-selection prompt and still waits for the provision-success notification.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-125 | Given Microsoft 365 Copilot can preserve underscores in one displayed agent name and omit them in another, neither target readiness nor the message-input assertion transforms or compares the generated app name; readiness instead requires a selected agent and its open chat with a visible message input, while a `chat-ready` message step requires only that agent chat's visible input.                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-126 | Given an OAuth browser check whose sign-in button suffix is generated from the current app name, authoring `expect.namePrefix: Sign in to` emits an accessible-name-prefix assertion rather than binding the check to a fixed service name; browser checks require exactly one of an exact `name` or a `namePrefix`, and reject neither or both before plan output.                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-127 | Given a valid `localUserEnvironment` entry, compilation opens a new integrated terminal, types and runs one compiler-owned mutation command, waits for a unique success marker emitted only after the file reread verifies the exact value, and closes the terminal before continuing; compilation emits no CodeAgent step for this mutation.                                                                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-128 | Given a semantic case, it requires one or more unique positive integer Azure DevOps work item IDs, preserves its engineering Scenario ID in the `scenario_id:*` tag, and serializes only the numeric work item IDs into `plan_metadata.description.workitem`, so test-run synchronization can resolve imported GitHub test-case parents.                                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-129 | Given a TypeSpec declarative-agent scaffold can leave a recommended-extension notification visible after project creation, `configureTypeSpecAction` clears all VS Code notifications through the Command Palette before opening its integrated terminal, so the terminal mutation starts from an unobstructed workbench.                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| VCB-130 | Given the Teams Collaborator Agent bundle, its Agents Playground case selects `Debug in Microsoft 365 Agents Playground`, requires no account login, and asserts one reply after sending the collaborator at-mention used by the legacy scenario, so the semantic case is a one-to-one replacement without adding an engine capability.                                                                                                                                                                                                                                                                                                                                                                                                                              |
| VCB-131 | Given the retained Azure OpenAI Copilot template scenarios for Weather Agent JavaScript and General Teams Agent JavaScript and Python, each legacy work item is authored as one remote or local semantic case using the existing language scaffold, lifecycle, Copilot target, open, and reply-check operations, so all six hand-recorded plans can be replaced without adding an engine capability.                                                                                                                                                                                                                                                                                                                                                                 |
| VCB-132 | Given the retained Basic Custom Engine Agent scenarios, TypeScript and JavaScript with OpenAI reuse the Azure OpenAI key and compatible v1 endpoint across remote and local Teams and Copilot, while TypeScript and JavaScript with Azure OpenAI preserve the legacy error-free reply checks across remote and local Copilot; all twelve cases preserve their work items and launch profiles.                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-133 | Given the retained RAG Customize local Copilot scenarios, TypeScript and JavaScript with OpenAI reuse the existing redirected OpenAI lifecycle and reply-only check, while TypeScript, JavaScript, and Python with Azure OpenAI reuse the existing error-free reply check; all five cases declare the Copilot feature flag and compose existing scaffold, file-check, local lifecycle, Copilot target, open-agent, and chat-check operations, so their hand-recorded plans can be replaced without adding an engine capability.                                                                                                                                                                                                                                      |
| VCB-134 | Given the retained RAG Customize remote Copilot scenarios, each TypeScript, JavaScript, and Python case provisions and deploys before selecting `Launch Remote in Copilot (Chrome)`; OpenAI cases reuse the Azure OpenAI key and compatible v1 endpoint, while Azure OpenAI cases preserve the legacy history prompt and error-free reply contract. All six cases declare the Copilot feature flag and preserve their work items.                                                                                                                                                                                                                                                                                                                                    |
| VCB-135 | Given the retained Custom API Azure OpenAI remote Teams scenarios, each TypeScript, JavaScript, and Python case preserves its legacy work item and provisions and deploys before selecting its language-specific remote profile: TypeScript and JavaScript select `Launch Remote in Teams (Chrome)`, while Python selects `Launch Remote (Chrome)`. Each case sends its language-specific legacy repairs prompt and asserts an error-free reply; the Python case also creates its virtual environment. All three cases compose existing scaffold, file-check, lifecycle, target, open-app, and chat-check operations, so their hand-recorded plans can be replaced without adding an engine capability.                                                              |
| VCB-136 | Given the retained Custom API OpenAI remote Teams scenarios for TypeScript and JavaScript, each case preserves its legacy work item, reuses the Azure OpenAI key and compatible v1 endpoint, provisions and deploys before selecting `Launch Remote in Teams (Chrome)`, sends `List all repairs without auth`, and asserts that the bot replied without an error.                                                                                                                                                                                                                                                                                                                                                                                                    |
| VCB-137 | Given the retained RAG Customize Azure OpenAI Playground scenarios, each TypeScript, JavaScript, and Python case preserves its legacy work item, requires no account login, selects `Debug in Microsoft 365 Agents Playground`, sends the legacy `hi` and `List Contoso history in table` prompts in order, and observes a reply to each; the Python case first creates its virtual environment. All three cases compose existing scaffold, file-check, target, open-app, and chat-check operations, so their hand-recorded plans can be replaced without adding an engine capability.                                                                                                                                                                               |
| VCB-138 | Given the retained Custom API Azure OpenAI Python Playground scenario, the semantic case preserves its legacy work item, creates its virtual environment, requires no account login, selects `Debug in Microsoft 365 Agents Playground`, sends `get repairs assign Karin`, and asserts that the bot replied. The case composes existing scaffold, file-check, Python-environment, target, open-app, and chat-check operations, so its hand-recorded plan can be replaced without adding an engine capability.                                                                                                                                                                                                                                                        |
| VCB-139 | Given the retained RAG Customize remote Teams scenarios, the Node OpenAI cases reuse the Azure OpenAI key and compatible v1 endpoint and preserve the `Compare Contoso Electronics plan` prompt, the Node Azure OpenAI cases preserve that prompt and the legacy error-free reply contract, and Python with Azure OpenAI preserves `List Contoso history in table` and the `1985` response assertion. All five cases preserve their work items and provision and deploy before selecting their language-specific remote profile: Node cases select `Launch Remote in Teams (Chrome)`, while Python selects `Launch Remote (Chrome)`; the Python case adds no virtual-environment step absent from its legacy flow.                                                   |
| VCB-140 | Given the OpenAI remote Teams replacements for Weather Agent TypeScript and JavaScript and General Teams Agent TypeScript, JavaScript, and Python, each remote case reuses the Azure OpenAI key and compatible v1 endpoint, provisions and deploys, launches its language-specific remote Teams profile, sends the legacy prompt, and observes a successful reply instead of preserving the legacy fake-key error contract.                                                                                                                                                                                                                                                                                                                                          |
| VCB-141 | Given a scaffold `file` check, the emitted CodeAgent instruction requires the supplied generated script to be executed without reinterpreting project files as VS Code `.code-workspace` files, requires its exact project directory under `/home/vscode/AgentsToolkitProjects/` to be read from that script, and forbids substituting `/workspace`, so runtime script regeneration preserves the compiler-owned file assertions without placing the dynamic app name in a description.                                                                                                                                                                                                                                                                              |
| VCB-142 | Except for the deferred invalid-key case (VCB-231), generated OpenAI cases use `${{secret:AZURE_OPENAI_API_KEY}}` and `${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1`: `localEnvironment` writes the endpoint for local launches and `remoteEnvironment` adds it to App Service Bicep `appSettings` before remote provision. `openAIModel` replaces exactly one hardcoded model other than `gpt-4o` or `gpt-4o-mini` with `gpt-4o-mini`; supported models emit no mutation. Every compiler-owned mutation executes the supplied script exactly as authored, reads its project directory under `/home/vscode/AgentsToolkitProjects/` from that script, and never substitutes `/workspace`.                                                                                 |
| VCB-143 | Given Microsoft 365 Copilot displays the open agent chat and its visible message input while the compact sidebar shows no selected-agent highlight, the shared Copilot readiness assertion accepts that state and does not require evidence from the `Agents` list.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-144 | Given the six retained default Message Extension plans, TypeScript and Python each cover remote Teams, local Teams, and Agents Playground through one generated replacement. Teams replacements preserve the recorded Actions and apps search, `test` search-command invocation, selected-result send, and posted result; remote cases select only `${{var:app_name}}dev`, while local cases select only `${{var:app_name}}local`. Playground replacements preserve the distinct Search Command, Action Command, and Link Unfurling invocations. The compiler selects language-and-host components and supplies the target-owned Teams suffix, while every pointer retains its recorded `dhash:` preconditions.                                                      |
| VCB-145 | Given the eight retained OpenAI and Custom API plans, each receives exactly one semantic replacement with its legacy work item, template, language, provider, and launch contract, and no unrecorded matrix combination is added. OpenAI cases reuse the Azure OpenAI key and compatible v1 endpoint, replace unsupported models where required, and use stable successful chat interactions instead of legacy welcome-only, generic-error, or suggested-prompt-only assertions. Custom API Azure OpenAI TypeScript and JavaScript launch Agents Playground, send the recorded repairs prompt, and assert a reply.                                                                                                                                                   |
| VCB-146 | Given the ten retained declarative-agent template success plans, each receives exactly one generated replacement with its legacy work item and no unrecorded matrix combination. Local cases sign in to Microsoft 365 and select their exact local Copilot profile; remote cases sign in to Azure and Microsoft 365, provision and deploy, then select `Preview in Copilot (Chrome)`. API Key cases materialize only credential expressions in the `dev` user environment. No Action and TypeSpec No Action preserve their distinct scaffold, lifecycle, file, and chat contracts.                                                                                                                                                                                   |
| VCB-147 | Given a declarative-agent template that publishes `Preview Local in Copilot (Chrome)`, compilation selects that exact first filtered launch profile, performs the existing Microsoft 365 browser sign-in, and reaches Copilot agent chat readiness after a preceding Microsoft 365 login; it requires neither Azure login, provision, nor deploy and reuses existing target and authentication components without adding coordinates.                                                                                                                                                                                                                                                                                                                                |
| VCB-148 | Given the non-SSO Tab scaffold app-name prompt, two inline `rejectedScaffoldTextAttempt` operations preserve the recorded invalid-character and overlength attempts in order, assert their exact validation messages, and return through the recorded Back and Default folder interactions before accepting the generated name. Unknown questions or reasons, extra fields, reordered attempts, unsupported templates, and attempts outside the app-name entry state fail before plan output.                                                                                                                                                                                                                                                                        |
| VCB-149 | Given a checked `da/no-action` project and `addDaCapability` with `capability: copilotConnector` and connection ID `testconnector`, compilation executes the recorded post-create Add Capability flow and allows a following file check to verify the connection in `appPackage/declarativeAgent.json`; unsupported templates, capability IDs, unsafe or empty connection IDs, missing fields, and extra fields fail before output.                                                                                                                                                                                                                                                                                                                                  |
| VCB-150 | Given a checked `da/no-action` project and `addDaAction` with the recorded repair-service HTTPS OpenAPI URL and `operations: all`, compilation executes the post-create Add Action flow and allows following checks to require the generated plugin, OpenAPI document, and action reference; unsupported templates, source or operations literals, non-HTTPS or empty URLs, missing fields, and extra fields fail before output.                                                                                                                                                                                                                                                                                                                                     |
| VCB-151 | Given a checked `da/api-plugin-from-existing-api` project and `regenerateDaAction` with `operationId: listRepairs`, compilation executes Regenerate Action, selects the suggested files, selects the supported operation through the coordinate-free multi-select flow, confirms regeneration, and allows a following plugin file check; unsupported templates, operation IDs, missing fields, and extra fields fail before output.                                                                                                                                                                                                                                                                                                                                  |
| VCB-152 | Given a checked TypeScript `default-bot` project that has logged in to Microsoft 365 and reached local Teams `chat-ready`, `packageApp` with `environment: local` executes the recorded Zip App Package flow and asserts the package success notification; unsupported templates, missing prerequisite state, invalid environment values, missing fields, and extra fields fail before output.                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-153 | Given stored Microsoft 365 credentials and a completed local `packageApp`, input-free `publishDeveloperPortal` executes the recorded Publish to Store in Developer Portal flow through `Status Submitted`, preserving every remaining pointer's recorded `dhash:` preconditions; missing package or credential state and any authored input fail before output.                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-154 | Given the seven named legacy plans, six new lowercase `feature-*.yml` sources and one existing `non-sso-tab.yml` case generate complete replacements, and their mapping rows are Full. The mislabeled `DA_No_Action_Add_Knowledge_Onedrive.json` and obsolete generic `DA_Add_Action_Import_Existing_API.json` plans are removed with Retired mapping rows because their retained behavior is covered elsewhere. `Basic_Tab_Remote_Debug.json` remains the single Partial case because the generated case omits the compiler-invalid provision-before-login path; four other blocked plans remain Not Mapped with evidence-backed blockers, and generation is idempotent.                                                                                            |
| VCB-155 | Given `userEnvironment` with `target: dev` or `target: playground` and a non-empty closed `variables` map of shell-safe names and values, compilation emits deterministic compiler-owned terminal mutations targeting only `env/.env.dev.user` or `env/.env.playground.user`, creates the target file when absent, upserts and verifies each value without logging it, and rejects unknown targets, extra fields, empty or invalid maps, and unsafe values before output.                                                                                                                                                                                                                                                                                            |
| VCB-156 | Given the nine retained Azure AI Search plans, Azure OpenAI in TypeScript, JavaScript, and Python covers remote Teams and Agents Playground, and OpenAI in those languages covers remote Teams. Each receives exactly one semantic replacement preserving its legacy work item, scaffold/check path, lifecycle, launch, and stable chat intent. Remote cases materialize search credentials in `dev`, and OpenAI cases additionally reuse the Azure OpenAI key, compatible remote endpoint, and supported model; Playground cases materialize credentials in `playground` and launch without account or remote lifecycle steps. Python creates its environment before launch, credentials remain expressions, and no extra provider/target combination is generated. |
| VCB-157 | Given the overlength app-name rejection has been asserted and Back returns to Workspace Folder, the resulting visual assertion describes only the currently visible Workspace Folder prompt and selectable Default folder; it does not require the current screenshot to prove the preceding rejection history.                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| VCB-158 | Given the retained Regenerate Action case, its scaffold uses the immutable `real-no-auth.yaml` revision `675fd5e0bf33ac3c4cb77a4eb51fc80461caff1d`, selects all from that single-operation document, and regeneration selects the supported `listRepairs` operation through the coordinate-free multi-select component. The compiler rejects regeneration from any other scaffold source or selection, confirmation must produce the `Action "action_1" updated successfully.` notification, and the final plugin check requires `listRepairs`; the case never claims that an OAuth2 operation marked `Unsupported Authorization type` is selectable.                                                                                                                |
| VCB-159 | Given a Python environment operation, the dependency prompt waits for the exact requirements file that the scaffolded template provides: `src/requirements.txt` for standard Python templates and `requirements.txt` for the Custom API template. The assertion names that visible selectable option instead of asking visual inference to distinguish an abstract square selection control from the prompt's select-all control.                                                                                                                                                                                                                                                                                                                                    |
| VCB-160 | Given `publishDeveloperPortal` after a completed local `packageApp`, the native package chooser uses its keyboard-opened Location field to enter and visibly verify the exact absolute `/home/vscode/AgentsToolkitProjects/${{var:app_name}}/appPackage/build/appPackage.local.zip` path, then submits it with the chooser's Open mnemonic, without pointer interactions. It still returns to the `Select Your App Package` prompt to confirm `appPackage.local.zip`.                                                                                                                                                                                                                                                                                                |
| VCB-161 | Given the Weather Agent TypeScript and JavaScript OpenAI Playground cases, each endpoint redirect uses a `playgroundEnvironment` operation that adds `OPENAI_BASE_URL` to the `envs` mapping in `m365agents.playground.yml` which writes `.localConfigs.playground`; the generated mutation must not target `m365agents.local.yml`, because the Playground launch does not consume `.localConfigs`.                                                                                                                                                                                                                                                                                                                                                                  |
| VCB-214 | For the basic CEA TypeScript and JavaScript plain OpenAI Playground cases, the generated plan sets `OPENAI_BASE_URL` to `${{env:AZURE_OPENAI_ENDPOINT}}/openai/v1` through `playgroundEnvironment` before the Playground launch. The redirect targets `m365agents.playground.yml` and its `./.localConfigs.playground` output, not `m365agents.local.yml`.                                                                                                                                                                                                                                                                                                                                                                                                           |
| VCB-215 | Within the General Teams and Azure AI Search bundles, only the Python plain OpenAI local Teams cases opt into `plainOpenAIEnvironment`. Their per-run container environment explicitly shadows `AZURE_OPENAI_ENDPOINT` with an empty string. The success cases retain the host-resolved key and `<gateway>/openai/v1` redirect; the deferred invalid-key case (VCB-231) uses plain OpenAI directly. The runner, Search settings and sibling cases are unchanged.                                                                                                                                                                                                                                                                                                     |
| VCB-162 | Given a checked `da/no-action` project, `workflowVersion.with.version: v1.9`, a preceding Microsoft 365 login, and `share` with the specified-users scope and an environment-backed email, compilation replaces and verifies only the top-level `m365agents.yml` version, executes the complete Share question flow without coordinates, and asserts the unsupported-workflow-version notification. The generated manual case authors `projectType`, `daTemplate`, `workspaceFolder`, and `appName` in the prompt order required by `da/no-action`, and replaces `DA_Error_Message_of_Legacy_Projects.json`; it preserves the current VSIX-to-engine compatibility contract but does not install or restart historical extension versions.                           |
| VCB-163 | Given the invalid-character app-name attempt has returned through Workspace Folder and the overlength attempt begins, its opening visual assertion describes only the currently visible Application Name prompt and readiness for text input; it does not require the current screenshot to prove the preceding invalid-character correction history.                                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-164 | Given a Chrome target that opens Microsoft 365 browser authentication at the account prompt, including when the address bar still owns focus, the authentication component waits for the page, focuses its email or username input with OCR using the existing recorded seed and no visual preconditions, asserts input focus, enters the account, and verifies the exact account in the input before submitting; an assertion alone must not replace the focus interaction.                                                                                                                                                                                                                                                                                         |
| VCB-165 | Given Microsoft 365 sidebar authentication at either its account-input or account-picker entry state, the email input and Use another account clicks use OCR with their existing recorded coordinate seeds and no visual preconditions; a semantic assertion guards every click, focused-input assertions guard account selection (`ctrl+a` before typing per VCB-229) and password typing, and `enter` submits the verified account instead of a `Next` coordinate, so layout changes and passkey suggestions cannot silently redirect credential entry.                                                                                                                                                                                                            |
| VCB-166 | Given a checked no-action declarative agent, `addDaCapability` with `capability: webSearch` and `searchType: url` requires one HTTPS `url`; `searchType: all` accepts no URL. Compilation performs the actual Add Capability flow, preserving semantic prompt guards and permitting subsequent manifest checks and provisioning. Unknown modes, unsafe or missing URLs, extra fields, and unsupported templates fail before output. The legacy Web Search migration must verify specific-site output and replacement by WebSearch without sites, and must not invent an omitted legacy input.                                                                                                                                                                        |
| VCB-167 | Given the standalone README-rendering E2E requirement is retired, the legacy README plan and dedicated generated README cases are absent, and `readme` is not a semantic check type. The legacy mapping records retirement as a scope decision, not replacement coverage. Scaffold compilation still waits for the new project window through its existing README-preview readiness assertion.                                                                                                                                                                                                                                                                                                                                                                       |

## Manifest Feature Compatibility

The manifest feature cases preserve existing product behavior, not a new product flow.
`configurePluginManifest` accepts only `mode: invalid-property` or `mode: file-reference`
on a checked `da/api-plugin-from-existing-api` scaffold. The compiler-owned structured
mutation either renames `name_for_human` to `name_for_humanaaaa`, preserving its value,
or assigns `$[file('./instruction.txt')]` to both `manifest.json.description.full` and
`ai-plugin.json.description_for_human`. Missing inputs, unsupported templates, extra
fields, and repeated mutations fail compilation. The mutation runs literally in the
integrated terminal and reports success only after writing and verifying its intended fields.

`validateManifest` takes no input and requires the invalid-property mutation after a
successful M365-only Provision. Its guarded keyboard flow invokes Validate Application,
selects manifest-schema validation, `manifest.json`, and `dev`, clears notifications,
and explicitly selects the Toolkit channel through Show Output Channels before requiring
Output to identify the invalid plugin property. Merely focusing the default Output channel
is insufficient. The file-reference case mutates before
Provision and checks both resolved `*.dev.json` artifacts for the known instruction
text and absence of `$[file(`. Both cases retain their original work item IDs.

| ID      | Runtime | Purpose                | Gate | Harness                      | Given / When / Then                                                                                                                                                                                                                                                                                                                                              |
| ------- | ------- | ---------------------- | ---- | ---------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-204 | L1      | scenario/compatibility | PR   | semantic compiler            | The two manifest feature cases compile independently with checked existing-API scaffolds, M365-only login, the original work item IDs, structured property/file-reference mutations, and the original negative-validation or dual resolved-artifact assertions. Unsupported mutation modes, fields, templates, order, and repeated mutations fail before output. |
| VCB-205 | L1      | surface/compatibility  | PR   | semantic compiler            | `validateManifest` accepts no inputs, requires provision followed by the invalid-property mutation, emits prompt-guarded keyboard selection, and asserts the plugin filename, invalid-property diagnostic, and exact mutated property in Toolkit Output. No fabricated coordinates, generated-code agent mutation, or swallowed validation failure is permitted. |
| VCB-206 | L1      | compatibility          | PR   | semantic compiler/filesystem | Once both generated manifest feature plans exist, the two legacy plans are removed. Per requester approval on November 4, 2026, removal does not depend on a passing UI replay. The mapping records migration separately from the actual UI result, preserving failed or blocked execution evidence.                                                             |

The corresponding L3 VscUse replays validate the replacement coverage but do not gate
legacy-file removal. Execute both generated replacements against the requested published
image and record provenance and actual run outcomes in the legacy mapping; never report
the migration status as proof that UI execution passed.

### Add Skill feature migration

The November 4, 2026 migration request preserves the approved Microsoft Learn MCP
declarative-agent workflow and changes only its test authoring model. No product
PRD, scenario behavior, or Frontier configuration changes are required.

A checked `da/mcp-server` project may author `addDaSkill` before provision or
launch, once per case:

```yaml
add-skill:
  type: addDaSkill
  with:
    name: test-skill
    description: A test skill for the MCP declarative agent.
    rejectedName: testSkill
    exposeToCopilot: false
```

The input mapping is closed. `name` is a literal skill name of 1–64 lowercase
letters, digits, or single separating hyphens, matching the product validator.
`description` is a non-empty, single-line literal of at most 1024 characters.
`rejectedName` is a non-empty, single-line literal that fails the skill-name
validator. Runner expressions are not accepted in these three fields.
`exposeToCopilot` must be `false`: this increment covers the existing default
agent-only scope, not skill import or exposure across Copilot surfaces.
Unsupported inputs, templates, repeated additions, and additions after provision
or launch fail compilation without emitting a partial plan.

The adapter focuses the Toolkit view and uses the recorded Development > Add
Skill entry. It guards each prompt, selects Create a new skill, submits the
rejected name, asserts the exact format error while the Skill Name prompt remains
open, clears the invalid input, and submits the valid name and description. It
then selects No, chooses the current project's Teams manifest, confirms Add, and
requires the success notification. Coordinates and visual preconditions come
from the retained CY261104 recording; YAML contains only semantic intent.

The independent `feature-da-add-skill-mcp` case retains the no-auth Microsoft
Learn MCP scaffold, dynamic project name, work item 39611826, and the declared
MCP dynamic-discovery flags without enabling Frontier. File checks prove the
generated skill frontmatter, its `agent_skills` registration, the retained MCP
action, and absence of an invalid-name skill file. M365-only sign-in and
successful provision precede Preview in Copilot (Chrome); the final browser
check identifies the generated agent by its dynamic name. A chat turn or an
external-service reply is not required by this workflow.

| ID      | Runtime | Purpose               | Gate                 | Harness                                                         | Given / When / Then                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| ------- | ------- | --------------------- | -------------------- | --------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| VCB-210 | L1      | operation-integration | PR                   | semantic compiler                                               | Given a checked MCP declarative agent and valid closed `addDaSkill` inputs, compilation accepts the new operation. Invalid names, descriptions, rejected-name fixtures, exposure choices, unknown fields, unsupported templates, repeated additions, and additions after lifecycle execution fail before output.                                                                                                                                                                                                                                                         |
| VCB-211 | L1      | surface/compatibility | PR                   | semantic compiler/components                                    | The emitted flow preserves the recorded Development entry, guarded keyboard choices, rejected camelCase name and exact format error, valid skill creation, default agent-only scope, manifest selection, confirmation, and success assertion. The independent case verifies skill files and retained MCP registration, then signs in to M365, provisions, and previews the named agent without adding Azure or external-chat dependencies.                                                                                                                               |
| VCB-212 | L1      | compatibility         | PR                   | semantic compiler/filesystem                                    | The YAML source deterministically produces manifest-owned `feature-da-add-skill-mcp.json`. Once its replacement coverage is validated, remove `Feature_DA_Add_Skill_MCP.json` and update the generated-to-legacy mapping and test index. Record the generated replacement's actual UI/CLI results separately from migration status; never substitute the old hand-recorded plan's passing result.                                                                                                                                                                        |
| VCB-213 | L1      | surface/compatibility | PR                   | semantic compiler and browser fixture                           | Local no-action Copilot preview handles its agent's optional Add before checking chat readiness. It clicks only that agent's visible Add, never a different agent or background button, and never requires Add to appear.                                                                                                                                                                                                                                                                                                                                                |
| VCB-216 | L1      | surface/compatibility | PR                   | semantic compiler and browser fixture                           | Copilot Chrome targets handle the current agent card by default without opt-ins. After browser authentication and before mandatory chat readiness, use that profile's loopback debug port and the published short name from the current project's environment-specific app manifest. Click an unambiguous, actionable Add and/or Open on the target agent's details at most once each. No click in an already-open chat, on an unavailable page, on a different agent, or when identity is ambiguous. Other targets, OAuth consent, chat and reply checks are unchanged. |
| VCB-217 | L1      | surface/compatibility | PR                   | semantic compiler and local recording                           | Only the Python Azure AI Search/Azure OpenAI and Custom API/OpenAI local Teams chat cases opt into the fresh-app entry. Require the named app's Add, install confirmation, visually guarded Open, then the original conversation, composer and reply checks. Reject this entry on other profiles or destinations; sibling cases do not change.                                                                                                                                                                                                                           |
| VCB-218 | L1      | operation-integration | PR                   | semantic compiler and run config                                | Within RAG Customize, only the Python plain OpenAI local Teams and Copilot plans clear `AZURE_OPENAI_ENDPOINT` in the app container. Both keep the host-resolved `OPENAI_BASE_URL` redirect to `/openai/v1`; the Copilot plan also keeps `TEAMSFX_CEA_ENABLED=true`.                                                                                                                                                                                                                                                                                                     |
| VCB-219 | L1      | operation-integration | PR                   | semantic compiler and run config                                | Within RAG Custom API, only `rag-custom-api-py-openai-local-teams` and `feature-local-debug-custom-api-without-openai-key` opt into `plainOpenAIEnvironment`. Both clear `AZURE_OPENAI_ENDPOINT` in the app container while the host still supplies the `/openai/v1` redirect.                                                                                                                                                                                                                                                                                           |
| VCB-220 | L1      | compatibility         | PR                   | semantic compiler                                               | The two DA pilots run Copilot Add/Open with the script executor, using the committed helper, profile port and built manifest path.                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| VCB-221 | L1      | surface/compatibility | PR                   | semantic compiler and browser fixture                           | The ten cases that stopped at the Copilot details card in attempts 2 or 3 of [run 46775214534](https://github.com/OfficeDev/microsoft-365-agents-toolkit/actions/runs/46775214534) run one optional Add/Open script after sign-in and before required chat readiness. Use the actual target's debug port and environment-specific built manifest. Preserve sibling behavior and downstream checks, including the preview-only MCP Entra case.                                                                                                                            |
| VCB-222 | L1      | compatibility         | PR                   | semantic compiler                                               | All Copilot Chrome targets, including the local RAG/Weather and remote TypeScript RAG cases, emit one `script`/`python` Add/Open step. A nonzero helper exit fails that step before chat readiness; a successful exit does not replace the required chat assertion.                                                                                                                                                                                                                                                                                                      |
| VCB-223 | L1      | surface/compatibility | PR                   | compiler and recorded plans                                     | Every local or remote Chrome preview targeting a Copilot agent chat handles that agent's optional card exactly once before requiring chat, without a case opt-in or an account-specific branch. Direct chat needs no click. Other targets, tool consent and reply assertions are unchanged.                                                                                                                                                                                                                                                                              |
| VCB-224 | L1      | operation-integration | PR                   | semantic compiler and filesystem                                | `projectEnvironment` uses a checked-in script to update the existing dev environment entry and read it back before continuing. Missing files, missing or duplicate keys, and invalid values fail without a success marker or value disclosure. Terminal layout is not evidence of persistence.                                                                                                                                                                                                                                                                           |
| VCB-225 | L1      | surface/compatibility | PR                   | recorded plan                                                   | The Regular DA action/capability preview waits for the Microsoft sign-in page, locates and verifies the account input, and submits the verified account with Enter instead of clicking a recorded Next coordinate. Password entry requires the focused password form for that account; sign-in failure is not skipped.                                                                                                                                                                                                                                                   |
| VCB-226 | L1      | surface/compatibility | PR                   | semantic compiler                                               | Only the authentication-configuration command accepts a clipped query. Its highlighted result must match the canonical title, or show the verified unique prefix and matching text up to an ellipsis. All other commands retain both the full query and highlighted-title checks.                                                                                                                                                                                                                                                                                        |
| VCB-227 | L1      | surface/compatibility | PR                   | recorded plan                                                   | Regular DA identifies the generated agent's active chat, focuses its editable message input, and verifies the draft there before sending. A sidebar entry, another agent's composer, or the generic Copilot layout is insufficient.                                                                                                                                                                                                                                                                                                                                      |
| VCB-228 | L1      | surface/compatibility | PR                   | browser helper and fixture                                      | `add-if-offered.py` clicks the target agent's unambiguous `Add`/`Open` control on full-page Copilot plugin details views (including landmark-labelled or nested `<main>`, zero-size dialog portals, action-bar wrappers, and same-level details section headings) while still rejecting wrong-agent, competing-peer, and recommendation-card buttons, and emits only safe structural diagnostic tokens on timeout.                                                                                                                                                       |
| VCB-229 | L1      | surface/compatibility | PR                   | semantic compiler and components                                | Microsoft 365 sign-in components select existing text in the focused account input with `ctrl+a` before typing the account and verify the entered account. Toolkit account sign-in submits through the scoped password-method helper; browser sign-in retains its guarded Enter submission. Neither path relies on a fixed Next coordinate.                                                                                                                                                                                                                              |
| VCB-230 | L1      | compatibility         | PR                   | compiler and checked-in plans                                   | Every `agent: "script"` step sets `parameters.show_script: true` so the VSC-Use Runner (`>= v1.1.1`) includes the redacted helper source in step output and HTML reports.                                                                                                                                                                                                                                                                                                                                                                                                |
| VCB-231 | L1      | compatibility         | PR                   | semantic compiler and checked-in plan                           | `feature-local-debug-ai-search-without-openai-keys` leaves OpenAI Key empty at scaffold, enters literal `fake` at F5 and supplies the separate Azure Search key. It sends the first Teams request, opens the Python Debug Console, waits for fresh request output and requires the recorded OpenAI 401 diagnostic prefix, not a chat reply or Search error.                                                                                                                                                                                                              |
| VCB-232 | L1      | operation-integration | PR                   | semantic compiler and script subprocess                         | All five independent DCR-update fixture stages emit one fixed `script`/`python` step with explicit project and payload arguments, no terminal or screenshot completion steps, no step retry and fail-closed error handling. Executing the generated verifier through the checked-in helper preserves its project working directory, output and exact nonzero exit status; success and failure are distinguished without an LLM. Existing UI Provision, ownership and stable-policy readback behavior remains unchanged.                                                  |
| VCB-233 | L1      | compatibility         | PR                   | compiler, helpers, and plans                                    | Compiler-owned file and Python requirements checks, Azure no-subscription verification and workspace mutations (`local-env`, `playground-env`, `remote-env`, `openai-model`, `remove-file`, `workflow-version`) use checked-in `agent: "script"` helpers (`tool: "python"`, `show_script: true`) instead of `agent: "code"`. Preserve step IDs, retry tags, bounded polling for read-only checks, path containment and readback assertions without disclosing secrets.                                                                                                   |
| VCB-234 | L1      | compatibility         | PR                   | semantic compiler and cases                                     | General Teams Agent and RAG workflow checks retain `provision:` and `deploy:`. Only CEA-enabled Copilot cases require `teamsApp/extendToM365` or Copilot launch profiles. Teams and Playground keep their own profiles without enabling CEA.                                                                                                                                                                                                                                                                                                                             |
| VCB-235 | L1      | surface/compatibility | PR                   | semantic compiler and cases                                     | MCP `addDaAction` with `authType: bearer-token` requires an `apiKey` secret reference. After the auth choice, verify the API Key prompt, enter the resolved value and confirm before checking the generated plugin.                                                                                                                                                                                                                                                                                                                                                      |
| VCB-236 | L1      | operation-integration | PR                   | workspace helper subprocess                                     | An existence-only file check accepts a binary embedded document without decoding it. Missing required files and invalid UTF-8 in a content check still fail.                                                                                                                                                                                                                                                                                                                                                                                                             |
| VCB-237 | L1      | operation-integration | PR                   | semantic compiler and fixture                                   | The GitHub OAuth reference variant writes and checks a single TypeSpec-escaped literal registration placeholder before packaging. The variant without a reference ID leaves the decorator absent.                                                                                                                                                                                                                                                                                                                                                                        |
| VCB-238 | L1      | surface/compatibility | PR                   | semantic compiler and recording                                 | For General Teams Agent local and remote Teams chat checks, wait for the reply link under the just-sent question and open that thread before verifying the completed assistant response. A reply count alone is not a response. Preserve content checks, send-only behavior, and other templates and hosts.                                                                                                                                                                                                                                                              |
| VCB-239 | L1      | operation-integration | PR                   | semantic compiler and cases                                     | Python Azure AI Search Playground waits for installed requirements before opening the terminal for its user environment. The notification center must not take focus between dependency selection and that terminal. Preserve all three environment inputs and the subsequent Playground launch and chat.                                                                                                                                                                                                                                                                |
| VCB-240 | L1      | surface/compatibility | PR                   | semantic compiler and recording                                 | General Teams Agent thread clicks use the recorded link position and its two local visual preconditions after the question-specific link assertion. Neither an OCR override nor a full-screen hash may redirect or gate this click.                                                                                                                                                                                                                                                                                                                                      |
| VCB-241 | L1      | surface/compatibility | PR                   | semantic compiler and browser fixture                           | After a scoped launch lands on idle Copilot home, retry only the verified original Toolkit preview once and require the intended agent. Do not redirect a conversation, draft, or modal, act on mismatched launch evidence, or skip the original action consent and response checks.                                                                                                                                                                                                                                                                                     |
| VCB-242 | L1      | surface/compatibility | PR                   | semantic compiler and case inventory                            | Each MCP authentication work item has one create-and-preview path for static OAuth (35613058) and Entra SSO (35613646), using the managed Copilot cases with their distinct credential prompts. Retire the duplicate GitHub MCP previews; preserve the no-auth, DCR and DCR update cases.                                                                                                                                                                                                                                                                                |
| VCB-243 | L1      | surface/compatibility | PR                   | semantic compiler and cases                                     | Both Collaborator local Teams and Playground cases confirm Azure OpenAI in the LLM service picker before checking the key prompt and entering the secret. Keep the existing host-specific launches and reply checks.                                                                                                                                                                                                                                                                                                                                                     |
| VCB-251 | L1      | surface/compatibility | PR                   | semantic compiler and cases                                     | Before and after OAuth, the shared static/DCR and standalone DCR update cases request the same compact, unfenced three-line `whoami` projection. Require the real tool result, a non-empty `client_id`, the expected tenant and `entra_user`.                                                                                                                                                                                                                                                                                                                            |
| VCB-252 | L1      | surface/compatibility | PR                   | semantic compiler and recording                                 | After Developer Portal sign-in, verify the app-catalog redirect and wait for the publish page without reloading the tab. The redirect alone is not readiness: require the Publish your app button before clicking it and Status Submitted afterwards.                                                                                                                                                                                                                                                                                                                    |
| VCB-253 | L1/L3   | surface/compatibility | PR / live validation | semantic compiler and real vscuse execution                     | Every explicit Deploy uses the existing lifecycle-completion component before remote preview: require the literal deploy success text, no active Deploy progress, and no failure or cancellation. A provision notification while Deploy is running cannot satisfy completion. Preserve the 900-second retry bound, provision behavior and first-message reply checks. This is a test-harness correction, not an application-readiness guarantee.                                                                                                                         |
| VCB-254 | L1/L3   | surface/compatibility | PR / live validation | semantic compiler and real vscuse execution                     | Returning Microsoft 365 sign-in presses Escape after account entry to dismiss Chrome's passkey autocomplete before verifying the account and requesting password sign-in. The guard requires the intended account, Next and no passkey suggestion. Preserve password focus and final account verification; do not bypass authentication policy or accept a security-key challenge as password readiness.                                                                                                                                                                 |
| VCB-255 | L1/L3   | surface/compatibility | PR / live validation | semantic compiler and log-helper subprocess                     | Every explicit Deploy captures Toolkit log offsets before its command and requires a newly started Deploy's exact successful execution summary before visual completion or preview. Reject stale deploy/provision successes, in-progress commands, failed summaries and missing/rotated logs. Poll internally for at most 900 seconds; a nonzero helper exit stops the case without retrying or weakening downstream checks.                                                                                                                                             |
| VCB-256 | L1/L3   | surface/compatibility | PR / live validation | semantic compiler and browser fixture                           | Current-turn Copilot hover clearing may dismiss the exact Get the Copilot mobile app promotion once, only in the owned agent chat with the sent message published and an unambiguous actionable Dismiss button beside Email me. Never send email, dismiss consent/unknown dialogs, act on a different agent or accept missing messages. Preserve the subsequent composer check and required current-turn reply.                                                                                                                                                          |
| VCB-257 | L1/L3   | surface/compatibility | PR / live validation | semantic compiler, browser fixture and real username-only probe | Microsoft 365 account submission uses the existing Chrome endpoint, verifies the intended account and Toolkit client before submitting Next, and selects only Microsoft's offered password alternative when the primary method defaults to a security key. Cancel that primary request at most once; reject wrong accounts/clients, missing alternatives and other challenges. Never type a password or bypass MFA. Preserve subsequent password and final-account checks.                                                                                               |
| VCB-258 | L1      | surface/compatibility | PR                   | browser/log fixture                                             | Owned Copilot hover checks recognize the expanded legacy launch URL that the current debugger logs when the template contains an account-hint placeholder. Verify its host, published title ID and known legacy query parameters, then use the canonical URL as identity evidence. Reject mismatched or unrecognized launches; add no navigation or weaker sent-message/composer checks, and preserve the existing guarded home-recovery contract.                                                                                                                       |

The current-turn hover helper handles only the verified mobile-app promotion as
an exception to its no-click behavior. It still rejects other modal dialogs and
requires the owned chat, published question and measured composer before reporting
success. Dismissing a promotion is not evidence that the agent replied.

For VCB-233, file checks use explicit `--path`, `--exists`/`--absent`, `--contains`
and `--not-contains` arguments rather than Base64. Runner `v1.1.1` treats the first
script exit as authoritative, so file checks poll internally with `--wait-seconds 120`
and Python requirements checks with `--wait-seconds 300`.

On November 4, 2026, the requester explicitly approved retiring the hand-recorded
Add Skill plan after compiler/parity validation even though trustworthy fresh
runtime replay is blocked by the external runner. For VCB-212, legacy-file removal
therefore does not depend on a passing generated UI/CLI replay. The migration
mapping must use `Migrated` and retain the actual blocker: CodeAgent changed a
valid generated assertion payload, the script exited with code 1, and the runner
still reported success. Neither that success flag nor the old plan's passing run
is evidence that the generated replacement passed.

## Resource-Group Reprovision Legacy Retirement

The legacy Bot and Tab resource-group-deletion plans do not verify recovery or successful
resource recreation. They provision once, issue an unverified Azure CLI deletion, and accept
any visible error from the next Provision. A failed login, failed deletion, unrelated deployment
error, or stale notification can therefore satisfy their final assertion.

The actual toolkit contract is shared, not template-specific: a cached resource-group name is
passed to `arm/deploy`, and
[`ArmErrorHandle.handleArmDeploymentError`](../../../../packages/fx-core/src/component/driver/arm/util/handleError.ts)
maps Azure's `ResourceGroupNotFound` to `ResourceGroupNotExistError`. The existing
[`handleArmDeploymentError case 1`](../../../../packages/fx-core/tests/component/driver/arm/utils.test.ts)
checks that exact error type. Normal Bot and Tab scaffold/provision/deploy coverage remains in
their existing generated remote cases.

Retire these two destructive L3 recordings without generated replacements. This is an explicit
test-scope decision, not a claim of full UI/deletion parity: the real Azure deletion sequence is
no longer replayed, while the precise shared error-mapping coverage remains at L1. No product
behavior or recovery guarantee changes, and no new cloud-deletion/cleanup capability is added
to the case engine. Keep the two original work item IDs and the owning L1 coverage in the mapping.

| ID      | Runtime | Purpose       | Gate | Harness                      | Given / When / Then                                                                                                                                                                                                                                                                                                                                                   |
| ------- | ------- | ------------- | ---- | ---------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-207 | L1      | compatibility | PR   | semantic compiler/filesystem | The legacy Bot and Tab delete-resource-group/reprovision plans are absent and explicitly mapped as Retired with work items 10744682 and 10744678 and the shared ARM error-mapping test as retained coverage. Existing generated Bot and Tab remote Provision/Deploy cases remain unchanged; retirement neither emits replacement plans nor adds cloud-deletion steps. |

## Basic CEA Foundry pilot

The requester approved Basic CEA as the first Foundry template family on
2026-12-16: preserve the 23 existing Azure OpenAI/OpenAI cases, validate the
TypeScript Playground pilot first, then reuse the proven Foundry steps for the
remaining language/target parity cases. The approved product contracts remain
[Foundry local debug](../../../01-product/scenarios/toolkit/local-debug-foundry-backed-agent.md)
and [Foundry provisioning](../../../01-product/scenarios/toolkit/provision-foundry-backed-agent.md).
The separate headless-workload proposal is still a draft; this increment does
not change the application's Azure CLI user / deployed managed-identity contract.

The requester approved the following case-engine acceptance criteria in chat on
2026-12-16 before implementation. The pilot uses an existing project endpoint and a verified real
chat deployment, never an APIM model key or a fabricated deployment name.

| ID      | Runtime | Purpose                | Gate                 | Harness                                           | Given / When / Then                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| ------- | ------- | ---------------------- | -------------------- | ------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-244 | L1      | scenario/compatibility | PR                   | semantic compiler and generated plans             | A Basic CEA Foundry scaffold selects the explicit Foundry provider and collects environment-backed project endpoint/model settings without API-key prompts. Generated-file checks require the project SDK and modern configuration. The existing 23 Basic CEA plans remain byte-for-byte unchanged.                                                                                                                                                                                                                                                                       |
| VCB-245 | L1      | operation-integration  | PR                   | compiler, scoped run config and script subprocess | A dedicated Azure CLI user login step runs in the app container as its VS Code OS user, before local/Playground debug. Use environment/secret references and stdin, never passwords in process arguments, files or logs. Verify the intended account and tenant, preserve the normal browser-login state, and fail closed for missing credentials, tenant mismatch, failed login or MFA. Do not substitute a service principal, assign roles or change product authentication.                                                                                            |
| VCB-246 | L1/L3   | scenario               | PR / live validation | compiler and real vscuse-ui/CLI execution         | The independent TypeScript Foundry Playground case creates its own workspace, uses the verified tenant fixture, starts the existing Playground target and requires a real nonempty model reply rather than the application's Foundry-access error fallback. Record the pinned image and actual UI/CLI results before expanding to the remaining 12 Foundry parity cases. No generic cloud cleanup or role-write capability is added by this pilot.                                                                                                                        |
| VCB-247 | L1/L3   | scenario/compatibility | PR / live validation | semantic compiler and generated plans             | Following the validated pilot, Basic CEA has 13 explicit Foundry cases: TypeScript and JavaScript each cover Playground, local/remote Teams and local/remote Copilot; Python covers Playground and local/remote Teams. Preserve all 23 legacy plans byte-for-byte. Local targets prepare the intended CLI user; remote targets supply the existing project ARM ID and use the normal Provision/Deploy/managed-identity flow. Every new chat check requires its current-turn reply and rejects the Foundry error fallback. Add no external resource/role setup or cleanup. |

```mermaid
flowchart TD
  Start([Fresh Basic CEA workspace]) --> Create[Create TypeScript CEA with Foundry connection]
  Create --> Files[Check project SDK and keyless model configuration]
  Files --> Login[Authenticate the intended Azure CLI user inside the container]
  Login --> Identity{Expected account and tenant verified?}
  Identity -- No --> Stop([Fail without credential fallback or role changes])
  Identity -- Yes --> Debug[Start Agents Playground]
  Debug --> Chat[Send a message and require a genuine model reply]
  Chat --> Verify[Validate the saved plan with clean vscuse CLI execution]
  Verify --> Reuse([Reuse proven Foundry steps for the remaining parity cases])
```

For these new chat checks, `expect.currentTurn: true` requires `replied: true`
and a completed, nonempty reply after the case's own sent message. The fixed
startup greeting alone is insufficient. This opt-in leaves the old reply
components and existing plans unchanged and does not require literal model
response text.

### Foundry parity expansion scope

After the pilot passed real UI validation and a clean 68/68-step CLI run, the
requester confirmed the full matrix and clarified: leave existing resource groups
and role assignments unchanged and focus on implementing cases. VCB-247 follows
that scope. There is no new external cloud fixture or cleanup capability.
Remote cases retain the normal new-resource-group Provision/Deploy flow; they
are authored and compiled here without running cloud provisioning during this
change. Their execution still performs the shipped product's provisioning and
managed-identity role assignment for the newly created application.

## Remaining Foundry template parity

The requester approved this extension in chat on 2026-12-16 and renewed the
implementation request on 2026-12-17 after the Basic CEA fixes. The existing
[Foundry PRD](../../../01-product/prd/foundry-project-agent-templates.md) and
[create](../../../01-product/scenarios/toolkit/create-foundry-backed-agent.md),
[local-debug](../../../01-product/scenarios/toolkit/local-debug-foundry-backed-agent.md),
and [provision](../../../01-product/scenarios/toolkit/provision-foundry-backed-agent.md)
scenarios already cover the behavior; no product-design change is needed.

| Family              | Languages                       | Existing targets per language                        | Additional Foundry cases |
| ------------------- | ------------------------------- | ---------------------------------------------------- | -----------------------: |
| Weather             | TypeScript, JavaScript          | Playground; Teams local/remote; Copilot local/remote |                       10 |
| General Teams Agent | TypeScript, JavaScript, Python  | Playground; Teams local/remote; Copilot local/remote |                       15 |
| RAG Customize       | TypeScript, JavaScript, Python  | Playground; Teams local/remote; Copilot local/remote |                       15 |
| Azure AI Search     | TypeScript, JavaScript, Python  | Playground; Teams local/remote                       |                        9 |
| Custom API          | TypeScript, JavaScript, Python  | Playground; Teams local/remote                       |                        9 |
| Collaborator        | TypeScript                      | Playground; Teams local                              |                        2 |
| Total               | 15 advertised language variants | Existing supported cells only                        |                       60 |

| ID      | Runtime | Purpose                | Gate                 | Harness                                                                 | Given / When / Then                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| ------- | ------- | ---------------------- | -------------------- | ----------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| VCB-248 | L1      | scenario/compatibility | PR                   | semantic compiler, authored cases and generated-plan filesystem         | Add exactly the 60 supported Foundry cells above, deduplicating legacy provider variants and retaining applicable launch flags, Python preparation and browser login. Preserve all 214 existing plans, including Basic CEA's 13 Foundry plans, byte-for-byte. Local targets prepare the intended CLI user; remote targets use project-environment inputs and normal managed-identity provisioning. Do not copy legacy missing/invalid-model-key feature cases into the keyless provider or add unsupported language/target combinations.                                                                                                                        |
| VCB-249 | L1/L3   | scenario/surface       | PR / live validation | compiler and existing Search fixture                                    | Search Foundry scaffolds additionally answer the `Embedding deployment name` prompt with an explicit existing Foundry embedding deployment. Retain Search credentials separately in the appropriate local/Playground/dev configuration; do not use legacy model keys, endpoints or embedding-variable names for Foundry. Reuse an existing compatible Search fixture without creating deployments, changing Search authentication or reindexing data.                                                                                                                                                                                                           |
| VCB-250 | L1/L3   | scenario/compatibility | PR / live validation | template-aware output checks and representative vscuse-ui/CLI execution | Check each language's actual SDK/model file and Foundry lifecycle while preserving family capabilities: Weather tools/cards, General conversation and recorded reply-thread navigation, Customize's shipped Contoso documents, Search retrieval, imported repair operations, and Collaborator task routing. Require current-turn replies and reject the Foundry error fallback without asserting arbitrary model wording or external service contents. Preserve existing Copilot hover handling. Validate representative new branches in the real UI and archived clean CLI runs; distinguish compiled coverage and external-fixture blockers from live passes. |

```mermaid
flowchart TD
  Start([Existing supported template/language/target cell]) --> Provider[Select Foundry and supply project/model inputs]
  Provider --> Search{Azure AI Search?}
  Search -- Yes --> Embedding[Supply existing embedding deployment and Search settings]
  Search -- No --> Files[Check modern output and preserved capability files]
  Embedding --> Files
  Files --> Target{Local or remote?}
  Target -- Local --> User[Prepare the intended Azure CLI user]
  Target -- Remote --> Deploy[Set dev lifecycle inputs and run normal Provision/Deploy]
  User --> Chat[Run the existing target and capability-specific chat]
  Deploy --> Chat
  Chat --> Reply[Verify the current reply, preserving thread/hover behavior]
  Reply --> Verify([Compatibility, compiler and representative UI/CLI validation])
```

Keep existing cases and their shared definitions unchanged. Add no independent
resource-group or role-assignment setup/cleanup, no product-authentication change,
and no guessed coordinates or refreshed legacy hashes. Only individually
executed cases count as live validation. External Search/API readiness is a
test-environment prerequisite, not authorization to alter those services.

Foundry file checks must not require and forbid the same generated path. JavaScript
entrypoints remain present; their TypeScript counterparts are absent. Local
environment updates must preserve valid blank lines inside the runtime `envs`
mapping and replace an existing key instead of duplicating it.

Copilot may temporarily show its generic heading and composer while an owned
agent turn is processing. Hover cleanup may recognize that state only when the
agent route's title ID matches the current project's environment and exact
Toolkit launch log, the sent message is published, and no modal or conflicting
agent heading is present. This does not satisfy or replace the completed-reply
assertion.

Weather checks supply a date and opt into `expect.weatherForecast: true`. This
requires concrete forecast data for the requested place/day, including a
temperature, in text or an Adaptive Card. A clarification is not a forecast.
This sample uses a local tool, so do not apply the remote-tool trace/result
assertion or require a tool name, exact random temperature, or fixed card layout.

## Boundary

### Remote MCP authentication fixture extension

The template UI suite covers authentication modes, not GitHub MCP as a service.
The managed static OAuth and Entra SSO cases own their respective work items.
They exercise the authenticated tool calls after fixture preparation, not the
unmodified scaffold's registration placeholder. With a supplied Entra SSO
registration ID, the fixture reuses the registration to avoid creating it and
writing the resulting application ID URI back to the shared Entra application.
That path does not verify creation of a new SSO registration.

Requester-approved integration requirements on 2026-10-21 add
`configureMcpAuth` for checked `da/mcp-server` scaffolds. It accepts one mode:
`static-oauth`, `dcr`, or `entra-sso`, matching the scaffold's auth answer. It
prepares only that case's generated workspace, not the mini project. Static
OAuth replaces facade-discovered endpoints with the supplied Entra endpoints;
DCR retains facade discovery without static credentials; only SSO may seed the
optional exported registration ID. With no SSO ID, the case retains creation and
adds guarded AAD configuration preserving the mini-owned URI/callback/scope/
preauthorization union. Reuse performs no AAD configuration.

Profiles come from explicitly supplied local files and are injected through
mode-scoped container environment references, never embedded credentials.
`toolCalled` on a chat expectation requires returned tool-specific result data
for that assistant turn; inline JSON is sufficient without debugger info or
a separate execution marker. A description or promise without a result is not.
See [the authentication integration contract](../../scenarios/da/mcp-auth-mode-integration.md)
for real-flow and tool-result requirements.

- Replacing the VscUse JSON plan format or recording UI.
- Exposing group IDs, coordinates, screenshots, selectors, or page URLs in case YAML.
- Exposing low-level VscUse `click`, `type_text`, `key_press`, or visual-precondition steps in case YAML.
- Supporting authored folder, file, password, or custom scaffold-answer UI types in V1.
- Defining inherited default sequences, reusable multi-step macros, or case-local step overrides.
- Defining or executing resource cleanup, teardown, or retention policy.
- Inferring product scenarios or generating all template/language/authentication combinations.
- Defining credentials in source control.
- Installing, activating, or restarting historical extension versions to reproduce their complete
  generated project output.
- Proving internal capability or tool invocation through traces, network interception, citations,
  or action-card structure in the V1 `chat` check.
