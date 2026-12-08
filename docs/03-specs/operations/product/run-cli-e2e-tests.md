# Operation — `run-cli-e2e-tests`

## Purpose

Select and execute CLI E2E cases in GitHub Actions without Azure DevOps Test
Plans or an Azure CLI service-principal login.

Requirement source: approved chat request to retire ADO test-plan integration
from the E2E workflow after its unconditional OIDC login blocked PR selection.
This is CI maintenance; no product PRD, UX scenario, or engine architecture
change is needed.

## Acceptance Criteria

| ID     | Criterion                                                                                                                                                                                                     | Runtime | Purpose       | Gate     | Harness                                 |
| ------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------- | ------------- | -------- | --------------------------------------- |
| E2E-01 | The E2E workflow has no ADO test-plan inputs, artifacts, synchronization, DevOps service-principal credentials, Azure login action, or OIDC permission.                                                       | L1      | scenario      | required | workflow regression test and actionlint |
| E2E-02 | PRs use the existing GitHub/Copilot selector, whose selected cases feed the execution matrix. An empty selection skips execution rather than expanding an empty matrix.                                       | L1      | scenario      | required | workflow regression test and actionlint |
| E2E-03 | Test-account authentication, test reports, schedules, manual case overrides, and coverage mode remain available. Cleanup runs after failed execution but skips when both execution and coverage were skipped. | L1      | compatibility | required | workflow regression test and actionlint |

## Flow

```mermaid
flowchart TD
  A[Workflow event] --> B{Mode}
  B -->|PR| C[GitHub and Copilot case selection]
  B -->|Schedule or manual cases| D[List requested cases]
  B -->|Manual coverage| E[Coverage execution]
  C --> F{Any selected cases?}
  D --> F
  F -->|Yes| G[GitHub Actions test matrix]
  F -->|No| H[Skip execution and cleanup]
  G --> I[Test report artifacts]
  G --> J[Cleanup even after test failure]
  E --> J
```

## Boundary

- Keep the existing selector and matrix rather than introducing VscUse-specific
  build, Docker, or workflow-dispatch orchestration.
- Do not remove authentication needed by tests that access Azure or Microsoft 365. Their existing test-account providers remain independent of Azure CLI
  login.
- Do not modify the same-tenant workflow, the shared ADO helper, or existing
  test-case metadata used by other consumers.
- Real cloud E2E execution is not part of local validation because it provisions
  and deletes resources.

## Invariants

- ADO availability and federated-identity configuration cannot block selection
  or execution in this workflow.
- Selected cases still execute through Mocha and publish their report artifacts.
- Scheduled and manually requested cleanup retain their existing account
  configuration and resource-prefix isolation.

## Verification

Run `node --test .github/scripts/tests/e2e-workflow.test.cjs` and actionlint against
`.github/workflows/e2e-test.yml`. The regression tests map one-to-one to the
acceptance criteria above.
