# Migrate a code-based agent to a Foundry project connection

## Metadata

- Created: 2026-12-14T06:23:45Z
- Last updated: 2026-12-14T06:23:45Z
- Status: approved
- PM owner: summzhan
- Engineer owner: @qinzhouxu
- Scenario group: toolkit
- Scenario ID: SCN-TOOLKIT-MIGRATE-AGENT-TO-FOUNDRY
- Primary goal: migrate
- Start state: A developer asks the Toolkit skill to work with an existing JS/TS/Python code-based agent using a non-project model connection.
- Success state: The developer either retains the existing connection by choice or approves a behavior-preserving Foundry migration with explicit configuration, identity and access setup.
- Lifecycle phases: [migrate, local-debug]
- Visual/state reference: migrate-agent-to-foundry.html

## Scenario

The repository-owned Microsoft 365 Agents Toolkit skill inspects the existing
code and configuration before recommending model-connection changes. It may
offer a Foundry project connection but must not describe every direct OpenAI call
as deprecated: the deprecated Teams AI wrappers, channel SDKs, model API and
Foundry project SDK are distinct.

The requester approved an explicit, consent-based migration flow in chat on
2026-12-14. Detection does not authorize file edits, cloud creation or IAM writes.
Declarative Agent routing remains with the existing DA/TypeSpec rules.

## Surfaces

- The Toolkit skill shipped with the VS Code extension; its existing create,
  debug, troubleshoot and deployment guidance links to the migration workflow.
- Existing CLI/lifecycle commands validate the selected project's behavior.
- No new `atk migrate` command is introduced.
- C#/Visual Studio migration is outside this iteration.

## States

- Existing project detected: inspect manifests, actual imports, dependencies,
  env names, lifecycle, instructions, memory, tools and retrieval.
- Non-project model connection: explain the optional Foundry choice and ask
  before editing. A decline continues the original task unchanged.
- Already modern: do not propose a redundant migration or overwrite the project.
- Classic Foundry or no project URL: guide the user to New Foundry and a compatible
  project. Explain that a portal toggle alone is not resource migration. Do not
  fabricate the endpoint or automatically create/migrate resources.
- Missing local access: guide `az login` to the intended tenant and ask an
  administrator for Foundry User access to the Foundry resource. Restart debug
  after setup; never request tokens or silently use model keys.
- Cloud deployment: explain managed identity, required scope and automatic versus
  administrator-managed assignment. Require explicit permission before IAM writes.
- Approved migration: change only model integration and directly dependent
  configuration, preserving application and channel behavior.
- Validation blocked: report the exact missing project/access prerequisite
  separately from completed offline validation; do not claim live access.

## User-visible outputs

- Explains detected SDK/provider and proposed edits before migration.
- Updates relevant source, dependency manifests, env references, runtime config,
  lifecycle, managed-identity/Bicep setup and README only after consent.
- Preserves tools, RAG/embeddings, per-conversation isolation, streaming,
  cards/citations/feedback and existing supported debug targets.
- Does not copy or print old secrets; removes only model-key dependencies made
  obsolete by the approved migration.
- Reports exact role/scope/principal instructions for administrator-managed
  setup instead of treating hosting provision as proof of model access.
- Records checks run, unresolved prerequisites and rollback/retry instructions.

## Flow

```mermaid
flowchart TD
  Inspect[Inspect actual project and DA routing] --> Supported{Supported code-based non-project connection?}
  Supported -- No --> Continue[Continue existing workflow]
  Supported -- Yes --> Offer[Explain optional migration and ask consent]
  Offer -- Decline --> Continue
  Offer -- Approve --> Project{Compatible project endpoint available?}
  Project -- No --> Guide[Guide New Foundry setup/manual migration; do not invent URL]
  Guide --> Prerequisite([Wait for required project configuration])
  Project -- Yes --> Plan[Confirm source/configuration changes and identities]
  Plan --> Access[Guide local user RBAC and cloud identity/admin handoff]
  Access --> Edit[Apply approved migration without replacing app]
  Edit --> Validate[Run affected checks and applicable existing local debug]
  Validate --> Report([Report verified results and any access/setup blockers])
```

## Validation notes

- Skill guidance must cover inspection, offer/decline, consent, old/new Foundry
  distinction, separate identities, RBAC administrator handoff and validation.
- Read-only requests never mutate files or assign roles.
- Live cloud changes and privileged IAM writes require separate explicit consent.
- Documentation/link checks are local. AI skill evaluations and live Azure
  validation are reported separately and must not be implied by static checks.
