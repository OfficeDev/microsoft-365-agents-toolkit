# Operation — `run-vscuse-test-plans`

## Purpose

Route top-level VscUse plans to independent GitHub Actions workflows by filename
prefix so release-focused plans can run daily while regular regression plans run
weekly.

Requirement source:
[OfficeDev/microsoft-365-agents-toolkit-test#26359](https://github.com/OfficeDev/microsoft-365-agents-toolkit-test/issues/26359).

## Acceptance Criteria

| ID     | Criterion                                                                                                                                                                                                     | Runtime | Purpose               | Gate     | Harness                             |
| ------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------- | --------------------- | -------- | ----------------------------------- |
| VTR-01 | Template runs select plans that do not start with `Feature_`, `Sample_`, or `Regular_`.                                                                                                                       | L1      | scenario              | required | workflow YAML                       |
| VTR-02 | Regular runs can be dispatched manually and are scheduled once per week.                                                                                                                                      | L1      | scenario              | required | workflow YAML                       |
| VTR-03 | Regular runs select only top-level `Regular_*.json` plans through the shared VscUse workflow.                                                                                                                 | L1      | scenario              | required | workflow YAML                       |
| VTR-07 | All callers of the shared workflow upload case and summary reports through APIM without a dispatch option, reusable workflow input, or environment flag.                                                      | L1      | compatibility         | required | workflow YAML                       |
| VTR-08 | APIM mode uploads the case report and its assets, and the summary as `index.html`, using one keyed binary `PUT` per file. Existing report links are published only after all required uploads return `201`.   | L1      | operation-integration | required | local HTTP server and workflow YAML |
| VTR-09 | APIM mode fails without a report key, a usable `index.html`, a response of `201`, or when a file exceeds the 100 MiB limit. It does not fall back to Azure CLI.                                               | L1      | operation-integration | required | local HTTP server                   |
| VTR-10 | The shared workflow routes the runner's Foundry and Vision clients to APIM using separate keys without changing the test-case Docker environment.                                                             | L1      | compatibility         | required | workflow YAML and config execution  |
| VTR-11 | VscUse workflows run without Azure DevOps access or OIDC login. The summary joins GitHub jobs to plan metadata and artifacts by full case ID, keeps static work-item links, and omits the linked-bugs column. | L1      | operation-integration | required | workflow YAML and report fixture    |
| VTR-12 | Every plan gets the same APIM root and template credential from the test-tenant settings. A missing key or a non-gateway endpoint fails preflight; runner credentials remain separate.                        | L1      | compatibility         | required | workflow YAML and preflight         |
| VTR-13 | A probe-only Template dispatch runs the native SDK route check against the effective shared CI settings, without starting UI plans, producing reports, or using runner credentials.                           | L1      | operation-integration | required | workflow YAML and SDK probe         |
| VTR-14 | All four UI workflows accept an exact runner version, default to `v0.2.67`, and preserve overrides in chained dispatches. Discovery rejects malformed and below-baseline versions before any case starts.     | L1      | compatibility         | required | workflow YAML and version selection |

## Flow

```mermaid
flowchart TD
  A[Top-level plan filename] --> B{Prefix}
  B -->|Feature_| C[Feature workflow]
  B -->|Sample_| D[Sample workflow]
  B -->|Regular_| E[Weekly regular workflow]
  B -->|Other| F[Template workflow]
  C --> G[Shared VscUse workflow]
  D --> G
  E --> G
  F --> G
```

## Boundary

- This operation does not change plan contents, plan IDs, step IDs, or execution
  behavior.
- This operation does not add the regular workflow to the daily
  template-to-feature-to-sample chain.
- This operation does not classify generated plans owned by
  `.vscuse-generated-plans`.

## Invariants

- Every top-level plan belongs to exactly one default workflow selector.
- Explicit `test_plan` workflow input continues to override default discovery.
- Scheduled regular runs use the shared retry, reporting, and notification
  behavior.

## APIM integration

The shared workflow always uses APIM for Foundry, Vision, and report uploads
across Template, Features, Samples, and Regular runs. There is no APIM switch.
The `vscuse_version` dispatch input selects the runner, independently of the
Docker image or template version. It defaults to `v0.2.67`, the verified CI
baseline. Specify an exact release such as `0.2.67` or `v0.2.67`; `latest`
and versions below the baseline are rejected. In particular, the published
`v0.2.6` CLI lacks `--groups-dir` and its runner has no Azure Vision key
configuration. Runs require these GitHub Actions secrets:

| APIM subscription  | Actions secret                      | Step environment variable |
| ------------------ | ----------------------------------- | ------------------------- |
| `azure-sdk-test`   | `VSCUSE_TEST_APIM_AZURE_OPENAI_KEY` | `VSCUSE_FOUNDRY_APIM_KEY` |
| `vscuse-vision-ci` | `VSCUSE_VISION_APIM_KEY`            | `VSCUSE_VISION_APIM_KEY`  |
| `vscuse-report-ci` | `VSCUSE_REPORT_APIM_KEY`            | `VSCUSE_REPORT_APIM_KEY`  |

The runner uses the APIM root as its Azure OpenAI endpoint and `/vscuse-vision`
as its Vision base URL. The generated run config references the keys through
dedicated APIM environment variables; the keys are not passed into the
test-case Docker environment or substituted for its `AZURE_OPENAI_API_KEY`.
The workflow uses
`https://apim-ai-atktest1022.azure-api.net/vscuse-report-upload/<guid>/<path>`
for writes and keeps the existing report proxy links for reads. Summary
generation uses GitHub job conclusions, downloaded artifacts, and checked-in
plan metadata. Numeric work-item IDs become links for readers; the pipeline
does not authenticate to Azure DevOps, query bugs, or dereference those links.
Report scheduling, APIM uploads, and email delivery are otherwise unchanged.

For live acceptance, dispatch a focused template plan with a report email
receiver so the summary job runs. Verify Foundry JSON and
SSE, native OCR (not coordinate fallback), and both report links with an
authorized reader.

For scaffolded apps, set Actions Variable `TEST_TENANT_AZURE_OPENAI_ENDPOINT`
to `https://apim-ai-atktest1022.azure-api.net` without a trailing slash.
Set Actions Secret `TEST_TENANT_AZURE_OPENAI_KEY` to a **template** subscription
key authorized for both model APIs, not a Foundry credential or a runner key.
Azure OpenAI clients receive the root; existing OpenAI plan steps append
`/openai/v1` when configuring the local, Playground, or deployed app.
There is no per-plan credential selection or direct-endpoint fallback.
For the General Teams and RAG Search Python local OpenAI cases, use the
per-plan config produced by `prepare-vscuse-config.cjs`: the host needs
`AZURE_OPENAI_ENDPOINT` to build `OPENAI_BASE_URL`, but the Python Teams SDK
selects the Azure client if that endpoint is also present and nonempty in the app.

Before switching the shared settings (also consumed by `ui-test.yml`), verify
chat and embeddings **through APIM with the template key**, using both SDK
formats: `api-key` with `/openai/deployments/{deployment}/...` and Bearer with
`/openai/v1/...`. Include `2024-10-21` chat and `2024-02-01` embeddings for
Azure AI Search templates, and check that `text-embedding-ada-002` returns
vectors from the expected Foundry deployment. Runner chat success alone is
not evidence of template access. Invalid credentials must still be rejected.

From the repository root, use the vscuse Python environment and run
`python packages/tests/vscuse/check-template-apim.py` with the candidate
`AZURE_OPENAI_ENDPOINT` and `AZURE_OPENAI_API_KEY` in the process environment.
It sends small synthetic requests through the two SDK clients using the same
key, checks for nonempty chat replies and 1,536-dimensional embeddings, and
exits nonzero if any route fails. It does not update GitHub or Azure settings.

After setting the shared Actions variable and secret, dispatch
`uitest-vscuse-template` on the intended ref with `template_apim_probe_only=true`.
Verify all five PASS lines in the `Verify template APIM routes` job before merging.
