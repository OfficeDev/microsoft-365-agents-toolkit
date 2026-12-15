{{#useFoundryProject}}# Teams Agent with Azure AI Search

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
FOUNDRY_EMBEDDING_DEPLOYMENT_NAME=<your-existing-embedding-deployment>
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

## Azure AI Search and embeddings

Keep the existing Azure AI Search endpoint, key and index setup configured.
Search-service authentication is separate from model authentication.
Chat inference uses the Foundry project SDK. Embeddings use the same account's
OpenAI v1 resource endpoint with the same Entra identity because project routing
does not support all embedding operations. For that reason this template's
Foundry User grant uses **account scope**, rather than project scope. This wider
scope is intentional and is reported in `FOUNDRY_ROLE_ASSIGNMENT_SCOPE`.
The embedding deployment must belong to that same Foundry account.

Use the existing index setup scripts with the selected environment loaded, then
debug the app to retrieve and cite search results.

## References

- [Foundry SDK and endpoint selection](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview)
- [Foundry role-based access](https://learn.microsoft.com/azure/foundry/concepts/rbac-foundry)
{{/useFoundryProject}}{{^useFoundryProject}}# Overview of the Chat With Your Data (Using Azure AI Search) template

This app template showcases how to build one of the most powerful applications enabled by LLM - sophisticated question-answering (Q&A) chat bots that can answer questions about specific source information right in the Microsoft Teams.
This app template also demonstrates usage of techniques like: 
- [Retrieval Augmented Generation](https://python.langchain.com/docs/use_cases/question_answering/#what-is-rag), or RAG.
- [Azure AI Search](https://learn.microsoft.com/azure/search/search-what-is-azure-search)
- [Microsoft Teams SDK](https://aka.ms/teams-ai-library-v2)

## Get started with the template

> **Prerequisites**
>
> To run the template in your local dev machine, you will need:
>
> - [Python](https://www.python.org/),  >=3.12,<3.14.
> - [Python extension](https://code.visualstudio.com/docs/languages/python), version v2024.0.1 or higher.
> - [Microsoft 365 Agents Toolkit Visual Studio Code Extension](https://aka.ms/teams-toolkit) latest version or [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teams-toolkit-cli).
{{#useAzureOpenAI}}
> - An account with [Azure OpenAI](https://aka.ms/oai/access).
{{/useAzureOpenAI}}
{{#useOpenAI}}
> - An account with [OpenAI](https://platform.openai.com/).
{{/useOpenAI}}
> - An [Azure Search service](https://learn.microsoft.com/en-us/azure/search/search-what-is-azure-search).
> - A [Microsoft 365 account for development](https://docs.microsoft.com/microsoftteams/platform/toolkit/accounts).

### Configurations
{{#useFoundryProject}}
Primary inference uses the async Foundry project SDK and Responses API. Project
endpoints do **not** route embeddings, so only embeddings use the same account's
`https://<account>.openai.azure.com/openai/v1/` endpoint with an async Entra token
provider. No model API key or unrelated model resource is used.

- Set `FOUNDRY_PROJECT_ENDPOINT`, `FOUNDRY_MODEL_DEPLOYMENT_NAME`, and
  `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME` in the selected `env/.env.<environment>` file
  for existing deployments in the same Foundry account. Deferred settings are
  collected before local startup.
- Locally run `az login --tenant <tenant-id>` with **Foundry User** on that existing
  account: resource-backed embeddings require account access, not only project
  access. Only the Azure CLI user is used; there is no credential-chain fallback.
- In Azure, `RUNNING_ON_AZURE=1` selects only the hosting identity identified by
  `FOUNDRY_MANAGED_IDENTITY_CLIENT_ID`. Keep these cloud settings out of local runs.
- Automatic RBAC requires role-assignment privileges at the existing account.
  Administrator-managed mode leaves access pending until an administrator grants
  the hosting identity **Foundry User** there. Allow for role propagation.
- For a 401/403, check the selected identity's tenant and account permissions,
  never a model key. Existing Azure AI Search key authentication and Teams
  channel authentication are unchanged.
- The runtime does not depend on the creation feature flag. Vector retrieval,
  conversation isolation, structured citations, AI annotations, and feedback remain.

See the [Foundry SDK and endpoint guide](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview).

{{/useFoundryProject}}
1. Open the command box and enter `Python: Create Environment` to create and activate your desired virtual environment. Remember to select `src/requirements.txt` as dependencies to install when creating the virtual environment.
{{#useAzureOpenAI}}
1. In file *env/.env.local.user*, fill in your Azure OpenAI key `SECRET_AZURE_OPENAI_API_KEY`, deployment name `AZURE_OPENAI_DEPLOYMENT_NAME`, endpoint `AZURE_OPENAI_ENDPOINT` and embedding deployment name `AZURE_OPENAI_EMBEDDING_DEPLOYMENT`.
{{/useAzureOpenAI}}
{{#useOpenAI}}
1. In file *env/.env.local.user*, fill in your OpenAI key `SECRET_OPENAI_API_KEY`. 
1. In this template, default model name is `gpt-3.5-turbo` and default embedding model name is `text-embedding-ada-002`. If you want to use different models from OpenAI, fill in your model names in [src/config.py](./src/config.py).
{{/useOpenAI}}
1. In file *env/.env.local.user*, fill in your Azure Search key `SECRET_AZURE_SEARCH_KEY` and endpoint `AZURE_SEARCH_ENDPOINT`.

### Setting up index and documents
{{#useFoundryProject}}
Sign in with `az login` and configure the local Foundry settings above first.
The script loads `env/.env.local` and `env/.env.local.user`, obtains embeddings
asynchronously with your CLI identity, and derives the index vector dimensions
from the selected deployment's output. Only the existing Search key is supplied:

```
python src/indexers/setup.py --ai-search-key <your-azure-ai-search-key>
```

{{/useFoundryProject}}
1. Azure Search endpoint `AZURE_SEARCH_ENDPOINT` is loaded from *env/.env.local.user*. Please make sure you have already configured it.
{{#useAzureOpenAI}}
1. Use the following command with your api key to create index and upload documents in `src/indexers/data`.
    ```
    python src/indexers/setup.py --api-key <your-azure-openai-api-key> --ai-search-key <your-azure-ai-search-key>
    ```
{{/useAzureOpenAI}}
{{#useOpenAI}}
1. Use the following command with your api key to create index and upload documents in `src/indexers/data`.
    ```
    python src/indexers/setup.py --api-key <your-openai-api-key> --ai-search-key <your-azure-ai-search-key>
    ```
{{/useOpenAI}}
1. You will see the following information indicated the success of setup:
    ```
    Create index succeeded. If it does not exist, wait for 5 seconds...
    Upload new documents succeeded. If they do not exist, wait for several seconds...
    setup finished
    ```
1. Once you're done using the sample it's good practice to delete the index. You can do so with the command `python src/indexers/delete.py --ai-search-key <your-azure-ai-search-key>`.

### Conversation with agent
1. Select the Microsoft 365 Agents Toolkit icon on the left in the VS Code toolbar.
1. In the Account section, sign in with your [Microsoft 365 account](https://docs.microsoft.com/microsoftteams/platform/toolkit/accounts) if you haven't already.
1. Press F5 to start debugging which launches your app in Teams using a web browser. Select `Debug in Teams (Edge)` or `Debug in Teams (Chrome)`.
1. When Teams launches in the browser, select the Add button in the dialog to install your app to Teams.
1. You will receive a welcome message from the agent, or send any message to get a response.

**Congratulations**! You are running an application that can now interact with users in Teams:

> For local debugging using Microsoft 365 Agents Toolkit CLI, you need to do some extra steps described in [Set up your Microsoft 365 Agents Toolkit CLI for local debugging](https://aka.ms/teamsfx-cli-debugging).

![alt text](https://github.com/OfficeDev/TeamsFx/assets/109947924/2c17e3e8-09c1-42b6-b47a-ac4234343883)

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
|`src/config.py`| Defines the environment variables.|
|`src/app.py`| Main module of the AI Search Bot, hosts a aiohttp api server for the app.|
|`src/azure_ai_search_data_source.py.py`| Handles data search logics.|
|`src/instructions.txt`| Defines the prompt.|

The following files are scripts and raw texts that help you to prepare or clean data source in Azure Search.

| File                                 | Contents                                           |
| - | - |
|`src/indexers/get_data.py`| Fetches data and creates embedding vectors.|
|`src/indexers/data/*.md`| Raw text data source.|
|`src/indexers/setup.py`| A script to create index and upload documents.|
|`src/indexers/delete.py`| A script to delete index and documents.|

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
Extend retrieval in `src/azure_ai_search_data_source.py` and project inference in `src/config.py`.
{{/useFoundryProject}}
## Additional information and references

- [Microsoft 365 Agents Toolkit Documentations](https://docs.microsoft.com/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
- [Microsoft 365 Agents Toolkit Samples](https://github.com/OfficeDev/TeamsFx-Samples)

## Known issue
- If you use `Debug in Microsoft 365 Agents Playground` to local debug, you might get an error `InternalServiceError: connect ECONNREFUSED 127.0.0.1:3978` in Microsoft 365 Agents Playground console log or error message `Error: Cannot connect to your app,
please make sure your app is running or restart your app` in log panel of Microsoft 365 Agents Playground web page. You can wait for Python launch console ready and then refresh the front end web page.
- When you use `Launch Remote in Teams` to remote debug after deployment, you might loose interaction with your agent. This is because the remote service needs to restart. Please wait for several minutes to retry it.{{/useFoundryProject}}