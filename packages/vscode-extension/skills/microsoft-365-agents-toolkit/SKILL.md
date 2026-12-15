---
name: microsoft-365-agents-toolkit
description: "Builds, tests, and deploys Microsoft 365 apps and agents for Teams and Copilot. Delegates all Declarative Agent workflows to WIQD except TypeSpec DA projects. Uses ATK for code-based agents, Teams apps, and Agents Playground. USE FOR: Custom Engine Agents, Teams apps, local testing, deployment, troubleshooting, Slack-to-Teams migration, and consent-based migration of legacy JS/TS/Python model connections to Foundry project SDK and Entra/RBAC authentication. DO NOT USE FOR: general web development or non-Microsoft-365 projects."
---

# Microsoft 365 Agents Toolkit Skill

Delegate every Declarative Agent workflow to the `wiqd` plugin except TypeSpec DA projects. Use ATK for TypeSpec DAs, non-DA Teams apps, code-based agents, and runtime testing.

## Declarative Agent Routing

Treat a request or project as a DA when the user explicitly says Declarative Agent, `appPackage/declarativeAgent.json` exists, or `appPackage/manifest.json` contains `copilotAgents.declarativeAgents`. The presence of `m365agents.yml` does not override these markers.

**Existing DA pre-delegation gate:** Before invoking any skill for an existing DA lifecycle request, inspect `m365agents.yml`, `m365agents.local.yml`, `tspconfig.yaml`, and `.tsp` sources for the TypeSpec markers below. If any marker is present, use ATK and never invoke WIQD. Invoke WIQD only after this inspection rules out a TypeSpec DA.

Route a DA to ATK only when the request explicitly identifies the `declarative-agent-typespec` capability or the project contains a TypeSpec DA marker: a `typeSpec/compile` lifecycle action, a `tspconfig.yaml` entry for `@microsoft/typespec-m365-copilot`, or a `.tsp` source importing `@microsoft/typespec-m365-copilot`. Invoke the `wiqd` plugin for every other DA, including DAs that need a new Azure-hosted API backend, contain backend source or deployment actions, attach existing OpenAPI or remote MCP services, or use Copilot Connector capabilities. The presence of `src/functions`, `package.json`, `m365agents.yml`, infrastructure files, a DA action, or an API plugin does not select ATK.

Once a DA is routed to WIQD, confirm that the `wiqd` skill is available in the current Copilot session. If it is missing, follow the installation preflight in [toolkit/declarative-agent-lifecycle.md](toolkit/declarative-agent-lifecycle.md); do not assume that the plugin is already installed or fall back to ATK.

When the skill is available, invoke it and let that plugin own the complete workflow, including coordination with Azure and Entra skills for new backends, discovery, prerequisites, authentication, EULA handling, command selection, file-based fallback, validation, and error recovery. Do not run `wiqd` commands directly or duplicate WIQD operational guidance in this skill.

Answer read-only DA schema, manifest, capability, example, and project-structure questions from local references without invoking the WIQD plugin.

## Existing Code-Based Agent Model Connections

After applying DA routing, inspect the actual language, imports, dependencies,
model client, environment references and lifecycle files of an existing
JS/TS/Python agent. Do not infer the connection from the channel SDK name alone.
`@microsoft/teams.ai` / `@microsoft/teams.openai` and their Python model wrappers
are legacy AI abstractions; Teams SDK and M365 Agents SDK themselves are not
replaced by the Foundry project SDK.

For a non-project OpenAI/Azure OpenAI connection, offer an **optional** migration
to Foundry project SDK + Microsoft Entra ID. Read
[Migrate to Foundry](foundry-migration/migrate-to-foundry.md) before migration work.
Do not silently migrate, block an unrelated task, or claim every direct OpenAI
SDK connection is deprecated. If the user declines, continue the original
workflow with its existing connection. Already project-backed applications do
not need a redundant migration. C#/Visual Studio migration is outside this flow.

## AI Behavior Guidelines

1. **Testing Strategy:** Test Declarative Agents in Microsoft 365 Copilot. For code-based agents and Teams apps, recommend Agents Playground first (faster, no M365 needed) and use the Teams workflow only if the user explicitly requests it.

2. **Environment Variables:** NEVER hardcode secrets or make up placeholder values. Always ask users for real values.

3. **Error Handling:** Read error messages carefully. Check `env/.env.local`, `.localConfigs`, and `atk auth list`. Common pitfalls:
   - **`AADSTS7000229`** → `aadApp/create` missing `generateServicePrincipal: true` in YAML — add it and re-provision
   - **Missing `TENANT_ID`** in `.localConfigs` → SDK uses wrong token authority → 401 from Bot Connector
   - **401 persists after auth fix** → devtunnel URL may be blacklisted — create a fresh tunnel
   - See [troubleshoot/troubleshoot.md](troubleshoot/troubleshoot.md) for full diagnostic steps

4. **Long-Running Commands — WAIT for completion:**
   - `atk new`, `atk provision`, `atk deploy` can take several minutes
   - Always wait for completion before running the next step (timeout 120000ms+)

5. **Local Service Startup — Hangs terminal (expected):**
   - `npm run dev`, `npm start`, `python app.py`, `devtunnel host`, etc. will hang — the process keeps running indefinitely
   - ALWAYS run as a background process (`isBackground=true`) — NEVER use `isBackground=false` for these commands
   - Do NOT wait for it to "finish" — verify startup by checking output for "listening on port" or tunnel URL
   - If errors appear, read logs, diagnose, fix, restart
   - Use a **NEW terminal** to launch Agents Playground or open Teams sideloading URL

6. **Monitor App Logs:** Periodically check background terminal output for runtime errors. If the app crashes, read the error, fix the root cause, and restart.

7. **Telemetry Tagging:** Before running any `atk` CLI commands, set the session environment variable so all CLI invocations are tagged as skill-initiated:
   ```bash
   export ATK_CLI_SKILL=true
   ```
   Run this once at the start of the session. All subsequent `atk` commands in the same terminal will inherit it.

## ATK CLI Setup

```bash
atk --version  # Must be > 1.1.5-beta
```

If ATK is not found or version is too old:

```bash
npm i -g @microsoft/m365agentstoolkit-cli@beta
```

## CLI Global Options

| Option | Meaning          | Recommendation                                                                                                                                                                   |
| ------ | ---------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `-i`   | Interactive mode | Always use `-i false` in automation to avoid hanging                                                                                                                             |
| `-f`   | Project folder   | Default to be current directory, used when specifying a custom folder. When scaffolding a new project, this is the parent folder where the project folder will be created under. |
| `-h`   | Command help     | Use `atk <command> -h` for quick syntax checks                                                                                                                                   |

## Sub-Skills

| Sub-Skill            | When to Use                                                                      | Reference                                                                    |
| -------------------- | -------------------------------------------------------------------------------- | ---------------------------------------------------------------------------- |
| **create-project**   | Scaffold new project from template, choose template, `atk new`                   | [create-project/create-project.md](create-project/create-project.md)         |
| **test-playground**  | Test locally with Agents Playground, `agentsplayground`, quick testing           | [test-playground/test-playground.md](test-playground/test-playground.md)     |
| **test-teams**       | Run on Teams, devtunnel, sideload, Teams testing, test in Copilot                | [test-teams/test-teams.md](test-teams/test-teams.md)                         |
| **provision-deploy** | Provision Azure resources, deploy to cloud, `atk provision`, `atk deploy`        | [provision-deploy/provision-deploy.md](provision-deploy/provision-deploy.md) |
| **troubleshoot**     | Fix errors, 401, port conflicts, YAML errors, stale bots                         | [troubleshoot/troubleshoot.md](troubleshoot/troubleshoot.md)                 |
| **slack-to-teams**   | Migrate Slack bot to Teams, cross-platform bridging, Block Kit to Adaptive Cards | [slack-to-teams/SKILL.md](slack-to-teams/SKILL.md)                           |
| **foundry-migration** | Inspect or migrate an existing JS/TS/Python agent model connection; explain RBAC or classic/new Foundry prerequisites | [foundry-migration/migrate-to-foundry.md](foundry-migration/migrate-to-foundry.md) |

> **MANDATORY:** Before executing any workflow, read the corresponding sub-skill document.

## Shared References

- [manifest-and-yaml.md](toolkit/manifest-and-yaml.md) — Project files, YAML config, env vars, .localConfigs flow
- [commands.md](toolkit/commands.md) — ATK CLI commands: package, validate, share, collaborate
- [templates.md](toolkit/templates.md) — Complete template catalog with language support
- [experts/](experts/index.md) — 100+ micro-expert files: Teams SDK, Slack SDK, cross-platform bridging, deploy, AI models, security, language conversion
- [docs/](docs/README.md) — Platform comparison guides: UI, messaging, identity, infrastructure, feature gaps

## Workflow Chains

Match user intent to the smallest valid workflow.

| User Intent                                                                                    | Workflow (read in order)                                            |
| ---------------------------------------------------------------------------------------------- | ------------------------------------------------------------------- |
| Build any non-TypeSpec DA, including one that needs a new backend | create-project (WIQD plugin) → test-teams (M365 Copilot) |
| Build a TypeSpec DA                                               | create-project (ATK) → follow generated ATK lifecycle    |
| Build a code-based agent or Teams app from scratch                                             | create-project → test-playground                                    |
| Test existing project locally                                                                  | test-playground (recommended) or test-teams                         |
| Deploy to Azure                                                                                | provision-deploy                                                    |
| Fix broken bot                                                                                 | troubleshoot → re-test                                              |
| Migrate Slack bot to Teams                                                                     | slack-to-teams                                                      |
| Inspect or migrate an existing code-based agent to a Foundry project connection | foundry-migration; ask approval before edits or IAM writes → applicable local test |

> **MANDATORY:** Before executing any slack-to-teams workflow, read [slack-to-teams/SKILL.md](slack-to-teams/SKILL.md) first. The sub-skill contains a routed expert system with 100+ micro-expert files for cross-platform bot development.

## ATK Project Context Resolution

Resolve config values only when missing. If a value is already known in the session, reuse it.

### Step 1: Detect ATK Project

Check the Declarative Agent markers above first. If none match and `m365agents*.yml` exists in the current folder, treat it as an ATK project and parse configuration.

### Step 2: Resolve Common Configuration

Resolve only variables referenced by the project's selected connection in
`m365agents*.yml`; never ask a Foundry project application for model API keys.
Legacy Azure OpenAI commonly references:
AZURE_OPENAI_API_KEY
AZURE_OPENAI_ENDPOINT
AZURE_OPENAI_DEPLOYMENT_NAME

Foundry project connections reference `FOUNDRY_PROJECT_ENDPOINT` and
`FOUNDRY_MODEL_DEPLOYMENT_NAME`, plus `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME` for
Azure AI Search. Local requests use the Azure CLI user; deployed requests use
the configured managed identity. See the migration workflow for role/scope
setup, administrator handoff and finding a compatible New Foundry project URL.

### Step 3: Collect Missing Values

If required values are missing, ask the user for only the missing ones.

Refer to [manifest-and-yaml.md](toolkit/manifest-and-yaml.md) for full config-file details.
