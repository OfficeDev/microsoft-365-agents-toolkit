{{#useFoundryProject}}# Teams Agent with Custom API

This project uses Microsoft Foundry project-backed model inference and Microsoft
Entra authentication. The application's instructions, local tools and conversation
logic remain in this project; no server-managed Foundry agent is required.

## Configure an existing Foundry project

Use an existing project and deployed model in your tenant. Set the following in
the selected environment file under `env/` (`.env.playground`, `.env.local`, or
`.env.dev`):

```dotenv
FOUNDRY_PROJECT_ENDPOINT=https://<account>.services.ai.azure.com/api/projects/<project>
FOUNDRY_MODEL_DEPLOYMENT_NAME=<your-existing-model-deployment>
```

The endpoint must be the project's HTTPS endpoint, not the resource's
`/openai/v1` endpoint. Deployment names are Azure deployment names, not necessarily
the underlying model IDs. The Toolkit asks for deferred values before local
startup; non-interactive execution requires these values in advance.
No model API key is needed or stored.

## Local debug

1. Install Azure CLI and sign in with `az login --tenant <your-tenant-id>`.
2. Select the intended subscription if necessary.
3. Ask your administrator to assign the "Foundry User" RBAC role (formerly
   "Azure AI User") to this CLI user account on the Foundry resource.
   After sign-in or permission changes, restart local debug and retry.
4. Start an existing debug target from VS Code, such as Agents Playground when
   available, or use the existing local lifecycle commands.

Local Foundry requests use **AzureCliCredential only**. The Toolkit's Azure
account sign-in and the bot's channel authentication are separate. There is no
fallback to application secrets, managed identity or a model API key locally.
Signing in does not itself grant Foundry permissions.

## Provision and deploy

Configure these additional values in the cloud environment:

```dotenv
FOUNDRY_PROJECT_RESOURCE_ID=/subscriptions/<subscription-id>/resourceGroups/<resource-group>/providers/Microsoft.CognitiveServices/accounts/<account>/projects/<project>
FOUNDRY_RBAC_MODE=automatic
```

The project ARM resource ID is different from the HTTPS endpoint. It must identify
the same account/project. Foundry may be in a different resource group or
subscription from the application, provided the provisioning identity can access
the required scopes.

The deployed application uses its user-assigned managed identity through
`ManagedIdentityCredential`; it never falls back to a developer account.
Generated Bicep configures `FOUNDRY_MANAGED_IDENTITY_CLIENT_ID` in the host.

### Automatic assignment

`automatic` creates a deterministic role assignment through Bicep. It requires
`Microsoft.Authorization/roleAssignments/write` at the Foundry assignment scope.
Contributor alone does **not** include this permission. Owner, Role Based Access
Control Administrator, or User Access Administrator may provide it, subject to
conditions and policy. The cross-resource-group Bicep module also requires
deployment permissions in the Foundry resource group.

The Toolkit checks assignment permissions before attempting automatic RBAC.
Interactive users can explicitly choose administrator-managed access when the
permission is unavailable or cannot be confirmed. Non-interactive automatic runs
stop with guidance. A preflight does not override deny assignments, conditions or
policy; an actual deployment may still reject an assignment.

### Administrator-managed assignment

If you cannot create role assignments, set:

```dotenv
FOUNDRY_RBAC_MODE=administrator-managed
```

Provisioning then creates the normal host and managed identity **without**
attempting a role assignment. Model access remains pending administrator setup.
After provisioning, share `FOUNDRY_PRINCIPAL_ID` and
`FOUNDRY_ROLE_ASSIGNMENT_SCOPE` from the selected cloud environment with your
administrator. The required role is Foundry User (formerly Azure AI User),
role ID `53ca6127-db72-4b80-b1b0-d745d6d5456d`.

An authorized administrator can run:

```azurecli
az role assignment create --assignee-object-id "<FOUNDRY_PRINCIPAL_ID>" --assignee-principal-type ServicePrincipal --role "53ca6127-db72-4b80-b1b0-d745d6d5456d" --scope "<FOUNDRY_ROLE_ASSIGNMENT_SCOPE>"
```

Complete the normal application deployment after provisioning. For a 401/403,
check the selected tenant, project/model configuration, the identity used in that
environment, and its assignment scope. New role grants may take several minutes
to propagate. Do not retry with a broader role or an API key to hide a failure.

## Custom API

The selected OpenAPI operations generate function definitions and local handlers.
The Responses tool loop invokes those handlers and preserves their Adaptive Card
results. Keep the API's own authentication and network prerequisites configured;
Foundry authentication does not grant access to your API.

## References

- [Foundry SDK and endpoint selection](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview)
- [Foundry role-based access](https://learn.microsoft.com/azure/foundry/concepts/rbac-foundry)
{{/useFoundryProject}}{{^useFoundryProject}}# Overview of the Chat With Your Data (Using Custom API) template

This app template is built on top of [Microsoft Teams SDK](https://aka.ms/teams-ai-library-v2).
This template showcases an agent app that responds to user questions like an AI assistant. This enables your users to talk with the AI assistant in Teams to find information.

## Get started with the template

> **Prerequisites**
>
> To run the template in your local dev machine, you will need:
>
> - [Python](https://www.python.org/) >=3.12,<3.14.
> - [Python extension](https://code.visualstudio.com/docs/languages/python), version v2024.0.1 or higher.
> - [Microsoft 365 Agents Toolkit Visual Studio Code Extension](https://aka.ms/teams-toolkit) latest version or [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teams-toolkit-cli).
{{#useOpenAI}}
> - An account with [OpenAI](https://platform.openai.com/)
{{/useOpenAI}}
{{#useAzureOpenAI}}
> - An account with [Azure OpenAI](https://aka.ms/oai/access).
{{/useAzureOpenAI}}

### Configurations
{{#useFoundryProject}}
Inference uses the async Foundry project SDK and Responses API. The Teams SDK
continues to provide channel communication, cards, AI annotations, and feedback;
deprecated Teams AI model wrappers are not used.

- Configure an existing `FOUNDRY_PROJECT_ENDPOINT` and `FOUNDRY_MODEL_DEPLOYMENT_NAME`
  in the selected `env/.env.<environment>` file, or supply deferred values before debug.
- Locally run `az login --tenant <tenant-id>` with **Foundry User** on the project.
  Only this Azure CLI user is used for model access. Model API keys, application
  secrets, managed identity, and credential-chain fallback are not used locally.
- In Azure, `RUNNING_ON_AZURE=1` selects only the hosting identity identified by
  `FOUNDRY_MANAGED_IDENTITY_CLIENT_ID`. Do not copy these settings into local runs.
- Automatic RBAC needs role-assignment privileges at the existing project.
  With administrator-managed access, ask an administrator to grant the hosting
  identity **Foundry User** there before inference; allow for role propagation.
- A 401/403 requires checking this identity's tenant and project access, not a model key.
  Channel and custom API authentication remain separate and unchanged.
- The runtime is independent of the creation feature flag.

The message handler loads generated `src/functions.json` and calls only registered
functions from `src/handlers.py`. Handlers receive namespace-style parameters
(`path` and `query` are dictionaries, `body` is the request body). Card/text results
are sent through Teams and returned with the matching Responses `call_id` before
inference continues. History is scoped to the current conversation.

See the [Foundry SDK guide](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview).

{{/useFoundryProject}}
1. Open the command box and enter `Python: Create Environment` to create and activate your desired virtual environment. Remember to select `requirements.txt` as dependencies to install when creating the virtual environment.
{{#useOpenAI}}
1. In file *env/.env.playground.user*, fill in your OpenAI key `SECRET_OPENAI_API_KEY=<your-key>`.
{{/useOpenAI}}
{{#useAzureOpenAI}}
1. In file *env/.env.playground.user*, fill in your Azure OpenAI key `SECRET_AZURE_OPENAI_ENDPOINT=<your-key>`, endpoint `SECRET_AZURE_OPENAI_ENDPOINT=<your-endpoint>` and deployment name `AZURE_OPENAI_DEPLOYMENT_NAME=<your-deployment-name>`.
{{/useAzureOpenAI}}

### Conversation with agent
1. Select the Microsoft 365 Agents Toolkit icon on the left in the VS Code toolbar.
1. In the Account section, sign in with your [Microsoft 365 account](https://docs.microsoft.com/microsoftteams/platform/toolkit/accounts) if you haven't already.
1. Press F5 to start debugging which launches your app in Microsoft 365 Agents Playground using a web browser. Select `Debug in Microsoft 365 Agents Playground`.
1. When Teams launches in the browser, select the Add button in the dialog to install your app to Teams.
1. You will receive a welcome message from the agent, or send any message to get a response.

**Congratulations**! You are running an application that can now interact with users in Teams:

> For local debugging using Microsoft 365 Agents Toolkit CLI, you need to do some extra steps described in [Set up your Microsoft 365 Agents Toolkit CLI for local debugging](https://aka.ms/teamsfx-cli-debugging).

![custom api template](https://github.com/OfficeDev/TeamsFx/assets/63089166/19f4c825-c296-4d29-a957-bedb88b6aa5b)

## What's included in the template

| Folder       | Contents                                            |
| - | - |
| `.vscode`    | VSCode files for debugging                          |
| `appPackage` | Templates for the application manifest        |
| `env`        | Environment files                                   |
| `infra`      | Templates for provisioning Azure resources          |
| `src`        | The source code for the application                 |

The following files can be customized and demonstrate an example implementation to get you started.

| File                                 | Contents                                           |
| - | - |
|`src/app.py`| Handles business logics for the Basic AI Chatbot.|
|`src/config.py`| Defines the environment variables.|
|`src/instructions.txt`| Defines the prompt.|
|`src/functions.json`| Defines the AI functions/tools that the agent can call to interact with external APIs.|
|`src/handlers.py`| Implements the function handlers that process API calls and render responses as adaptive cards.|

The following are Microsoft 365 Agents Toolkit specific project files. You can [visit a complete guide on Github](https://github.com/OfficeDev/TeamsFx/wiki/Teams-Toolkit-Visual-Studio-Code-v5-Guide#overview) to understand how Microsoft 365 Agents Toolkit works.

| File                                 | Contents                                           |
| - | - |
|`m365agents.yml`|This is the main Microsoft 365 Agents Toolkit project file. The project file defines two primary things:  Properties and configuration Stage definitions. |
|`m365agents.local.yml`|This overrides `m365agents.yml` with actions that enable local execution and debugging.|
|`m365agents.playground.yml`|This overrides `m365agents.yml` with actions that enable local execution and debugging in Microsoft 365 Agents Playground.|

## Extend the template

{{^useFoundryProject}}
To extend the Basic AI Chatbot template with more AI capabilities, explore [Microsoft Teams SDK documentation](https://aka.ms/m365-agents-toolkit/teams-agent-extend-ai-python).
{{/useFoundryProject}}
{{#useFoundryProject}}
Extend model inference with the Foundry Responses API; keep API operations in the generated handlers.
{{/useFoundryProject}}

## Additional information and references

- [Microsoft 365 Agents Toolkit Documentations](https://docs.microsoft.com/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
- [Microsoft 365 Agents Toolkit Samples](https://github.com/OfficeDev/TeamsFx-Samples)

## Known issue
- If you use `Debug in Microsoft 365 Agents Playground` to local debug, you might get an error `InternalServiceError: connect ECONNREFUSED 127.0.0.1:3978` in Microsoft 365 Agents Playground console log or error message `Error: Cannot connect to your app,
please make sure your app is running or restart your app` in log panel of Microsoft 365 Agents Playground web page. You can wait for Python launch console ready and then refresh the front end web page.
- When you use `Launch Remote in Teams` to remote debug after deployment, you might loose interaction with your agent. This is because the remote service needs to restart. Please wait for several minutes to retry it. {{/useFoundryProject}}