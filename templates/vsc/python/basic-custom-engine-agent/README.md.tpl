{{#useFoundryProject}}# Basic Custom Engine Agent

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

## References

- [Foundry SDK and endpoint selection](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview)
- [Foundry role-based access](https://learn.microsoft.com/azure/foundry/concepts/rbac-foundry)
{{/useFoundryProject}}{{^useFoundryProject}}# Overview of the Basic Custom Engine Agent template

This app template is built on top of [Microsoft 365 Agents SDK](https://aka.ms/m365sdkdocs).
This template showcases a custom engine agent app that connects to your own LLM and responds to user questions like an AI assistant. This enables your users to talk with the AI assistant in Teams to find information.

## Get started with the template

> **Prerequisites**
>
> To run the template in your local dev machine, you will need:
>
{{^useFoundryProject}}
> - [Python](https://www.python.org/), version 3.8 to 3.11.
{{/useFoundryProject}}
{{#useFoundryProject}}
> - [Python](https://www.python.org/), >=3.12,<3.14.
{{/useFoundryProject}}
> - [Python extension](https://code.visualstudio.com/docs/languages/python), version v2024.0.1 or higher.
> - [Microsoft 365 Agents Toolkit Visual Studio Code Extension](https://aka.ms/teams-toolkit) latest version or [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teams-toolkit-cli).
{{#useAzureOpenAI}}
> - An account with [Azure OpenAI](https://aka.ms/oai/access).
{{/useAzureOpenAI}}
{{#useOpenAI}}
> - An account with [OpenAI](https://platform.openai.com/).
{{/useOpenAI}}
> - A [Microsoft 365 account for development](https://docs.microsoft.com/microsoftteams/platform/toolkit/accounts).

### Configurations
{{#useFoundryProject}}
This project uses the async Foundry project SDK and Responses API, with the
Microsoft 365 Agents SDK for channel communication.

- Use an existing Foundry project and model deployment. Set `FOUNDRY_PROJECT_ENDPOINT`
  and `FOUNDRY_MODEL_DEPLOYMENT_NAME` in the selected `env/.env.<environment>` file,
  or supply deferred values when the Toolkit asks before debugging.
- Locally, run `az login --tenant <tenant-id>` as a user with **Foundry User** access
  on that project. Only the Azure CLI user's identity is used for model access;
  no application secret, model API key, or managed-identity fallback is used.
- In Azure, the generated settings select `RUNNING_ON_AZURE=1` and
  `FOUNDRY_MANAGED_IDENTITY_CLIENT_ID`. The runtime uses only this hosting identity.
  Keep those cloud identity settings out of local execution.
- Automatic RBAC requires role-assignment privileges at the existing project.
  In administrator-managed mode, an administrator must grant the hosting identity
  **Foundry User** on that project before inference will work. Allow for propagation.
- A 401/403 requires checking the selected identity's tenant and scoped access,
  not supplying a model key. Channel authentication remains separate.
- The creation feature flag is not required to run an already generated project.

See the [Foundry SDK and endpoint guide](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview).

{{/useFoundryProject}}
1. Open the command box and enter `Python: Create Environment` to create and activate your desired virtual environment. Remember to select `src/requirements.txt` as dependencies to install when creating the virtual environment.
{{#useAzureOpenAI}}
1. In file *env/.env.local.user*, fill in your Azure OpenAI key `SECRET_AZURE_OPENAI_API_KEY`, deployment name `AZURE_OPENAI_DEPLOYMENT_NAME` and endpoint `AZURE_OPENAI_ENDPOINT`.
{{/useAzureOpenAI}}
{{#useOpenAI}}
1. In file *env/.env.local.user*, fill in your OpenAI key `SECRET_OPENAI_API_KEY`. 
1. In this template, default model name is `gpt-4o`. If you want to use a different model from OpenAI, fill in your model name in [src/config.py](./src/config.py).
{{/useOpenAI}}

### Conversation with agent
1. Select the Microsoft 365 Agents Toolkit icon on the left in the VS Code toolbar.
1. In the Account section, sign in with your [Microsoft 365 account](https://docs.microsoft.com/microsoftteams/platform/toolkit/accounts) if you haven't already.
1. Press F5 to start debugging which launches your app in Teams using a web browser. Select `Debug in Teams (Edge)` or `Debug in Teams (Chrome)`.
1. When Teams launches in the browser, select the Add button in the dialog to install your app to Teams.
1. You will receive a welcome message from the agent, or send any message to get a response.

**Congratulations**! You are running an application that can now interact with users in Teams:

> For local debugging using Microsoft 365 Agents Toolkit CLI, you need to do some extra steps described in [Set up your Microsoft 365 Agents Toolkit CLI for local debugging](https://aka.ms/teamsfx-cli-debugging).

![ai chat agent](https://user-images.githubusercontent.com/7642967/258726187-8306610b-579e-4301-872b-1b5e85141eff.png)

## What's included in the template

| Folder       | Contents                                            |
| - | - |
| `.vscode/`   | VS Code files for debugging                         |
| `appPackage/` | Templates for the Teams application manifest        |
| `env/`       | Environment files                                   |
| `infra/`     | Templates for provisioning Azure resources          |
| `src/`       | The source code for the application                 |

The following files can be customized and demonstrate an example implementation to get you started.

| File                                 | Contents                                           |
| - | - |
|`src/agent.py`| Handles the agent app logic, built with Microsoft 365 Agents SDK.|
|`src/config.py`| Defines the environment variables.|
|`src/app.py`| Hosts the agent using aiohttp|


## Additional information and references

- [Microsoft 365 Agents Toolkit Documentations](https://docs.microsoft.com/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
- [Microsoft 365 Agents Toolkit Samples](https://github.com/OfficeDev/TeamsFx-Samples)
- [Microsoft 365 Agents SDK](https://github.com/microsoft/Agents)
- [Microsoft 365 Agents for Python](https://github.com/microsoft/Agents-for-python)
- [Microsoft 365 Agents SDK QuickStart](https://github.com/microsoft/Agents/tree/main/samples/python/quickstart)
{{/useFoundryProject}}