# Operation — `run-vscuse-test-plans`

## Purpose

Route top-level VscUse plans to independent GitHub Actions workflows by filename
prefix so release-focused plans can run daily while regular regression plans run
weekly.

Requirement source:
[OfficeDev/microsoft-365-agents-toolkit-test#26359](https://github.com/OfficeDev/microsoft-365-agents-toolkit-test/issues/26359).

## Acceptance Criteria

| ID     | Criterion                                                                                                                                                                                                                                                                                                  | Runtime | Purpose               | Gate     | Harness                             |
| ------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------- | --------------------- | -------- | ----------------------------------- |
| VTR-01 | Template runs select plans that do not start with `Feature_`, `Sample_`, or `Regular_`.                                                                                                                                                                                                                    | L1      | scenario              | required | workflow YAML                       |
| VTR-02 | Regular runs can be dispatched manually and are scheduled once per week.                                                                                                                                                                                                                                   | L1      | scenario              | required | workflow YAML                       |
| VTR-03 | Regular runs select only top-level `Regular_*.json` plans through the shared VscUse workflow.                                                                                                                                                                                                              | L1      | scenario              | required | workflow YAML                       |
| VTR-07 | All callers of the shared workflow upload case and summary reports through APIM without a dispatch option, reusable workflow input, or environment flag.                                                                                                                                                   | L1      | compatibility         | required | workflow YAML                       |
| VTR-08 | APIM mode uploads the case report and its assets, and the summary as `index.html`, using one keyed binary `PUT` per file without a client-side file size limit. Existing report links are published only after all required uploads return `201`.                                                          | L1      | operation-integration | required | local HTTP server and workflow YAML |
| VTR-09 | APIM mode fails without a report key, a usable `index.html`, or a response of `201`. It does not fall back to Azure CLI.                                                                                                                                                                                   | L1      | operation-integration | required | local HTTP server                   |
| VTR-10 | The shared workflow routes the runner's Foundry and Vision clients to APIM using separate keys without changing the test-case Docker environment.                                                                                                                                                          | L1      | compatibility         | required | workflow YAML and config execution  |
| VTR-11 | VscUse workflows run without Azure DevOps access or OIDC login. The summary joins GitHub jobs to plan metadata and artifacts by full case ID, keeps static work-item links, and omits the linked-bugs column.                                                                                              | L1      | operation-integration | required | workflow YAML and report fixture    |
| VTR-12 | Legacy API-key template plans get the same APIM root and template credential from the test-tenant settings. A missing key or a non-gateway endpoint fails their preflight; runner credentials remain separate. Foundry-project applications instead use their direct project fixture and no model API key. | L1      | compatibility         | required | workflow YAML and preflight         |
| VTR-13 | A probe-only Template dispatch runs the native SDK route check against the effective shared CI settings, without starting UI plans, producing reports, or using runner credentials.                                                                                                                        | L1      | operation-integration | required | workflow YAML and SDK probe         |
| VTR-14 | All four UI workflows accept an exact runner version, default to `v1.1.1`, and preserve overrides in chained dispatches. Discovery rejects malformed and below-baseline versions before any case starts.                                                                                                   | L1      | compatibility         | required | workflow YAML and version selection |
| VTR-15 | Retry transient image transfer failures at most twice before starting the case. Permanent errors and exhausted retries fail the job. Do not rerun the case or upload a nonexistent report.                                                                                                                 | L1      | operation-integration | required | workflow and shell fixture          |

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

## Local execution without Docker Desktop

Local vscuse needs a Linux container backend with a Docker-compatible API and
a `docker` executable discoverable by the runner's Python process. Docker
Desktop is not a prerequisite; do not reinstall it merely to restore a missing
Docker CLI. Dockerfiles, the standalone Docker CLI, and independent engines
can continue to be used.

| Backend                           | Guidance for existing vscuse cases                                                                                                                                                                             |
| --------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Standalone Docker CE/Moby in WSL2 | Prefer this path when minimizing differences from the Ubuntu CI Docker Engine setup. Keep the runner and engine in the same WSL distribution.                                                                  |
| Podman / Podman Desktop           | A candidate through its Docker-compatible API, not a verified drop-in replacement for this repository's runner. Validate the exact runner, image, and case before switching.                                   |
| WSL Containers (`wslc`)           | Distinct from installing Docker Engine in WSL2. Its own CLI/API does not establish compatibility with the current runner's Docker calls; do not substitute it without validating an adapter or runner support. |
| GitHub Actions                    | Continue using the existing vscuse workflows when no local backend is available; local Docker Desktop removal does not change those jobs.                                                                      |

Record validation for the exact backend, runner, image, and plan. A passing
WSL2 smoke run does not establish Podman compatibility or coverage of every case.
Changing the backend normally does not require changing plans, groups, or
`docker.image_name`; do not rewrite case behavior to hide setup failures.

### WSL2 setup boundary

1. Use one WSL2 Linux distribution for the standalone engine, Docker CLI,
   Python `>=3.12`, vscuse/vscuse-ui, and repository tooling.
   Follow the engineering owner's approved engine installation procedure;
   the [Docker Engine Ubuntu guide](https://docs.docker.com/engine/install/ubuntu/)
   documents the standalone packages, not Docker Desktop.
2. Install the authenticated vscuse release wheel into an activated Linux
   Python virtual environment. Do not invoke Windows Python, `docker.exe`,
   or `vscuse.exe` through WSL interop. Use PowerShell (`pwsh`) inside WSL
   when following the skills' PowerShell examples; Windows-only interpreter
   discovery and installation paths need Linux equivalents.
3. Make credentials available in that runtime. A Windows PowerShell session's
   environment, GitHub login, and Docker credential store are not automatically
   the WSL setup. The Windows `set-azure-env.ps1` workflow is not an implicit
   credential bridge. Use an approved Linux credential source, or an explicit
   Windows bootstrap that forwards only required variables into the Linux
   runner process through stdin. Do not put secret values in command-line
   arguments, generated configs, logs, or persistent user environment settings.
   GitHub CLI may similarly remain on Windows when its token is passed to the
   Linux registry client through stdin; remove temporary registry auth files.
4. Pull the provenance-checked published image, or rebuild the branch-specific
   local image. Do not assume Docker Desktop's images or volumes were migrated
   to the new engine. Preserve any remaining data before removing old storage;
   do not delete WSL distributions as a troubleshooting shortcut.
5. Keep the CLI and runner on the local Linux engine socket. Do not expose an
   unauthenticated Docker TCP listener to connect Windows to WSL. Verify the
   Web UI and noVNC are reachable from the Windows browser; localhost
   forwarding depends on the WSL/network configuration.

Use the [shared local setup skill](../../../../.github/skills/local-vscuse-validation/SKILL.md)
for wheel access, credentials, image provenance, template routing, feature
flags, and unique per-run report directories.

### Local credentials and runner routing

Use the existing gitignored `set-azure-env.ps1` default profile unless a specific
supported profile was requested. Profile names and parameter validation are
machine-local; do not hardcode a tenant profile in a shared skill or launcher.
If script trust or execution policy blocks loading, classify it as a setup
failure and obtain the user's confirmation before changing that file's trust.
Do not bypass execution policy or ask for secret values in chat.

The shared config uses runner-specific names. A local profile may instead
provide equivalent non-secret resource settings under legacy names:

| Runner environment variable       | Possible local profile source |
| --------------------------------- | ----------------------------- |
| `VSCUSE_AZURE_OPENAI_ENDPOINT`    | `AZURE_OPENAI_ENDPOINT`       |
| `VSCUSE_AZURE_OPENAI_API_VERSION` | `AZURE_OPENAI_API_VERSION`    |
| `VSCUSE_AZURE_OPENAI_MODEL`       | `AZURE_OPENAI_MODEL`          |
| `VSCUSE_AZURE_VISION_ENDPOINT`    | `AZURE_VISION_ENDPOINT`       |

Make any mapping explicit and process-scoped after verifying the intended
resource. Configure model authentication and the Vision key separately.
For local APIM execution, reference approved gateway credentials through
`azure_openai.api_key` and `azure_vision.api_key` in an ignored run config,
and set `azure_openai.use_azure_credential` to `false`. A local profile's
existing model/Vision key names may be mapped explicitly when those credentials
are intended and validated for the runner; do not assume a template key is a
runner key, overwrite test-case credentials, or change the CI secret contract.
Keep key values in the process environment, not the config file.

Honor the configured local endpoints. The CI-specific `/vscuse-vision` base
path below is not a suffix to append to every local APIM endpoint. Probe the
effective model and native Vision clients independently with small synthetic
inputs: require a nonempty chat reply and OCR of known text. A working model
request does not establish Vision access; a `401` on an assumed alternate route
does not invalidate a profile endpoint that has not been tested.

For a focused smoke plan with no shared group references, an ignored
Linux-native workbench containing an unchanged copy of that plan can avoid
indexing the entire library over a Windows mount. Apply any intentional
recording edits back to the repository source before final validation, and
always run the final CLI check against that source plan.

### Podman compatibility boundary

Start a Linux Podman machine and follow the official
[Docker compatibility guidance](https://podman-desktop.io/docs/migrating-from-docker/managing-docker-compatibility).
Use the machine's reported socket or Windows named pipe, and configure
[`DOCKER_HOST`](https://podman-desktop.io/docs/migrating-from-docker/using-the-docker_host-environment-variable)
in the session that launches vscuse when required. Confirm both the runner's
API client and its Docker CLI subprocesses reach the same backend; selecting a
Docker CLI context alone does not prove that the API client follows it.

Keep a standalone Docker CLI on the runner's `PATH`. A PowerShell alias or
function named `docker` is not an executable discoverable by Python
subprocesses. Test registry authentication, image startup, `inspect`, `exec`,
`cp`, mounts, and port forwarding rather than assuming CLI similarity means
full compatibility. Do not silently change privileges or security settings
to work around a failed compatibility check.

See the [WSL Containers overview](https://learn.microsoft.com/windows/wsl/wsl-container)
for its separate CLI/API contract; the ability to run the same container image
does not by itself establish vscuse compatibility.

### Backend migration acceptance

- From the runner's environment, verify `docker version` reaches both client
  and server, `docker info` reports a Linux backend matching the selected
  image architecture, and `docker run --rm hello-world` succeeds.
- Verify the Python process can find `docker` and the selected ATK image can
  be pulled using credentials configured for the replacement backend.
- Run a focused existing case with the intended image, template routing,
  feature flags, and credentials. Confirm shared groups resolve, noVNC and
  UI actions work, and an `agent: code` step produces its expected side
  effect through the host-side Docker CLI.
- Finish with a clean `vscuse execute` run and preserve its exit code,
  `run.log`, and `test_report.html` under a unique
  `.local/test-reports/<timestamp>-<plan-name>/` directory. A successful
  `hello-world`, container startup, or code-step status without its expected
  side effect is not sufficient.
- Report the backend, runner version, image tag/digest, plan, and observed
  result without secrets. Classify API, CLI, mount, port, or credential
  failures as setup failures before considering product or case changes.

## Foundry project template fixture

Foundry-backed template cases use the real project service, independently of
the APIM subscriptions used by the vscuse model/OCR driver. Their project must
already exist, and the chat deployment name must be read back from that account;
do not infer it from the runner's model or fabricate a project URL.

| Case input                                      | Shared workflow source                                                                   |
| ----------------------------------------------- | ---------------------------------------------------------------------------------------- |
| `AZURE_AI_FOUNDRY_PROJECT_ENDPOINT`             | Actions Variable `AZURE_AI_FOUNDRY_PROJECT_ENDPOINT`                                     |
| `FOUNDRY_MODEL_DEPLOYMENT_NAME`                 | Actions Variable `AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT_NAME`                                |
| `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME`             | Actions Variable `AZURE_AI_FOUNDRY_EMBEDDING_DEPLOYMENT_NAME` (Search cases only)        |
| `AZURE_AI_FOUNDRY_PROJECT_RESOURCE_ID`          | Actions Variable `AZURE_AI_FOUNDRY_PROJECT_RESOURCE_ID` (remote cases only)              |
| `AZURE_ACCOUNT_NAME` / `AZURE_ACCOUNT_PASSWORD` | Existing Azure test-account credential secrets                                           |
| `M365_TENANT_ID`                                | Existing test-directory variable; must match the intended CLI account and project tenant |

`app_auth:foundry-cli-user` is generated only for a case with the typed Azure CLI
user login step. `prepare-vscuse-config.cjs` forwards those account/password/tenant
references into that app container and explicitly clears its legacy model API
keys/endpoints. Runner APIM credentials remain separate. Existing plans/configs
without this tag are unchanged.

The fixed helper runs as the same `vscode` OS user as the application and obtains
the intended user's Azure CLI session without a password in a process argument.
It disables credential-bearing CLI file logging/telemetry, verifies account and
tenant, and checks token acquisition for the Foundry audience. Missing inputs,
MFA, authentication errors or an identity mismatch fail the case; the helper does
not disable policies, grant roles, use a service principal or change product auth.

The test tenant owns the pre-existing per-user Foundry User grants; see the
[tenant-setup runbook](https://github.com/OfficeDev/microsoft-365-agents-toolkit-test/tree/main/skills/atk-tenant-setup).
A user grant does not authorize a deployed managed identity. Local/Playground
and cloud-managed-identity validation are separate, and assignment read-back is
not proof of model inference. New chat assertions must identify the reply to the
case's own message, not accept the fixed startup greeting as a model response.

Search cases retain their existing Search credentials separately from the
Foundry model identity. Their embedding deployment must already exist in the
same Foundry account and be compatible with the existing Search index. A chat
deployment is not an embedding deployment. Do not create model deployments,
reindex shared data or change Search authentication during case authoring;
classify an incompatible or unavailable Search fixture as a setup blocker.

The requester excluded additional resource-group and role-assignment setup or
cleanup from this case-authoring change. Remote cases use the normal Toolkit
Provision/Deploy flow and additionally require the existing project's ARM ID in
Actions Variable `AZURE_AI_FOUNDRY_PROJECT_RESOURCE_ID`. No external fixture,
role cleanup or resource-group cleanup is introduced. Authoring/compiling these
plans does not provision cloud resources; executing a remote plan performs the
normal product provisioning, including its new app's managed-identity grant.

## APIM integration

The shared workflow always uses APIM for Foundry, Vision, and report uploads
across Template, Features, Samples, and Regular runs. There is no APIM switch.
The `vscuse_version` dispatch input selects one runner for all plans, independently
of the Docker image or template version. The default and minimum is `v1.1.1`.
A blank input also uses the default;
an override must be an exact published version at or above the minimum.
Run from `packages/tests/vscuse/vscode-test-cases` with `--project-path .`
and `--groups-dir groups`. Helper paths are relative to the test project, not
to `plans/`. Selecting the runner does not convert existing `agent: code` steps.

Script steps attempt before/after screenshots, including on nonzero exit or
timeout. A screenshot failure does not change the script result, and secret
arguments suppress the after screenshot. Source is omitted unless the step
sets `parameters.show_script: true`, which shows the executed source with known
secret values masked. Reported step duration includes all attempts and retry waits.

CI runs require these GitHub Actions secrets:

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
