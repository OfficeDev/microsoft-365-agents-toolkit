# Provision a Foundry-backed agent

## Metadata

- Created: 2026-12-09T08:29:20Z
- Last updated: 2026-12-09T08:29:20Z
- Status: approved
- PM owner: summzhan
- Engineer owner: @qinzhouxu
- Scenario group: toolkit
- Scenario ID: SCN-TOOLKIT-PROVISION-FOUNDRY-BACKED-AGENT
- Primary goal: provision
- Start state: A developer has a modern agent project and an existing Foundry project/model, and starts cloud provisioning.
- Success state: Hosting and managed identity are provisioned with automatic model access, or administrator-managed access is explicitly reported as pending.
- Lifecycle phases: [provision]
- Visual/state reference: provision-foundry-backed-agent.html

## Scenario

A deployer provisions the normal hosting resources for a newly generated modern
agent. The deployed application accesses an existing Foundry project using its
managed identity. The deployer chooses automatic Bicep role assignment or an
administrator-managed access path without needing to create a new Foundry project.

The [Foundry template PRD](../../prd/foundry-project-agent-templates.md) owns the
requirements. Deploying application code remains the existing deployment flow.

## Surfaces

- VS Code and CLI interactive: the existing cloud provisioning flow.
- CLI non-interactive: explicit configuration and actionable errors, without
  attempting interactive recovery.
- C#/Visual Studio and legacy projects retain their existing provisioning.

## States

- Configuration required: resolve project/model values and the existing Foundry
  project's ARM resource id; do not confuse the HTTPS endpoint with an ARM id.
- Access mode required: explain "Automatic role assignment requires
  Microsoft.Authorization/roleAssignments/write at the Foundry scope.
  Contributor alone does not grant this permission. An administrator can
  configure access instead."
- Automatic access: generated Bicep assigns the least-privilege required Foundry
  role to the application's managed identity at the applicable scope.
- Missing assignment privilege: present "Use administrator-managed access" and
  "Cancel" in interactive flows. Non-interactive flows fail with instructions
  for configuring administrator-managed mode or obtaining the required grant.
- Administrator-managed access: provision hosting/identity without attempting
  role assignment. Explain "Resources are provisioned; Foundry access requires
  administrator setup before the deployed agent can call the model."
- Assignment rejected despite preflight: explain the authorization/policy failure
  and recovery path rather than silently switching modes or claiming success.
- Access pending propagation: identify propagation as a possible cause and
  provide a bounded retry/recheck instruction, without granting broader roles.
- Legacy or modern project after creation options change: honor the project's own
  persisted provisioning contract.

## User-visible outputs

- Persists `FOUNDRY_PROJECT_ENDPOINT`, `FOUNDRY_MODEL_DEPLOYMENT_NAME`,
  `FOUNDRY_PROJECT_RESOURCE_ID`, and
  `FOUNDRY_RBAC_MODE=automatic|administrator-managed` in the selected cloud
  environment using existing configuration conventions.
- Preserves and deploys the normal hosting resources and managed identity for
  the selected template.
- Generated `infra/azure.bicep` and its modules conditionally create the
  Foundry role assignment only in automatic mode; parameter files and lifecycle
  YAML pass the selected access mode and existing project scope consistently.
- Configures deployed app settings for Foundry and the selected managed identity,
  without model API keys or developer credentials.
- Administrator-managed mode reports the identity principal id, exact Foundry
  scope, required role, and administrator assignment instructions. It does not
  report model access as verified.
- Automatic-mode failures provide equivalent administrator recovery information
  when the principal/scope are known; no privilege escalation or fallback to
  model API keys occurs.
- Does not create or alter Foundry model deployments, assign roles to the local
  developer, or widen the application's grant to subscription-level access.

## Flow

```mermaid
flowchart TD
  Start([Start existing cloud provisioning]) --> Contract{Modern project configuration?}
  Contract -- No --> Legacy[Use unchanged legacy provisioning]
  Contract -- Yes --> Config[Resolve Foundry endpoint, model, ARM scope and access mode]
  Config --> Mode{Automatic assignment?}
  Mode -- No --> Manual[Provision hosting and managed identity without role creation]
  Mode -- Yes --> Privilege{Assignment privilege available?}
  Privilege -- No --> Choice{Interactive recovery?}
  Choice -- Administrator-managed --> Manual
  Choice -- Cancel or non-interactive --> Explain[Stop with permission and administrator guidance]
  Privilege -- Yes --> Auto[Deploy hosting, managed identity and Bicep role assignment]
  Auto --> Result{Assignment accepted?}
  Result -- No --> Failure[Report authorization or policy failure and recovery]
  Result -- Yes --> Done([Resources and identity access configured])
  Manual --> Pending([Resources provisioned; administrator access setup remains pending])
```

## Validation notes

- REQ-FP-06 through REQ-FP-10 apply.
- L1 lifecycle/scaffold tests cover both modes, deferred configuration, scoped
  Bicep role-assignment output, missing privilege, cancellation, non-interactive
  recovery, rejected assignment, and explicit pending-access messages.
- Compatibility coverage proves old projects gain no extra Foundry/RBAC
  requirement and modern projects retain this flow independently of creation options.
- L2 cloud checks require authorized test resources and caller profiles with and
  without role-assignment permission; include a rerun with existing assignments.
- L3 UI checks cover permission explanation, mode selection, cancellation and
  administrator handoff. No cloud changes are authorized by drafting this scenario.
