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
{{/useFoundryProject}}{{^useFoundryProject}}{{^useFoundryProject}}# Overview of the Chat With Your Data (Using Azure AI Search) template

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
> - [Node.js](https://nodejs.org/), supported versions: 22
> - [Microsoft 365 Agents Toolkit Visual Studio Code Extension](https://aka.ms/teams-toolkit) version 5.0.0 and higher or [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
{{#useOpenAI}}
> - An account with [OpenAI](https://platform.openai.com/) and [Azure AI Search](https://azure.microsoft.com/en-us/products/ai-services/ai-search).
{{/useOpenAI}}
{{#useAzureOpenAI}}
> - Prepare your own [Azure OpenAI](https://aka.ms/oai/access) resource and [Azure AI Search](https://azure.microsoft.com/en-us/products/ai-services/ai-search).
{{/useAzureOpenAI}}

> For local debugging using Microsoft 365 Agents Toolkit CLI, you need to do some extra steps described in [Set up your Microsoft 365 Agents Toolkit CLI for local debugging](https://aka.ms/teamsfx-cli-debugging).

1. First, select the Microsoft 365 Agents Toolkit icon on the left in the VS Code toolbar.
{{#useOpenAI}}
1. In file *env/.env.playground.user*, fill in your OpenAI key `SECRET_OPENAI_API_KEY=<your-key>`. And fill in your Azure AI search key `SECRET_AZURE_SEARCH_KEY=<your-ai-search-key>` and endpoint `AZURE_SEARCH_ENDPOINT=<your-ai-search-endpoint>`.
{{/useOpenAI}}
{{#useAzureOpenAI}}
1. In file *env/.env.playground.user*, fill in your Azure OpenAI key `SECRET_AZURE_OPENAI_API_KEY=<your-key>`, endpoint `AZURE_OPENAI_ENDPOINT=<your-endpoint>`, deployment name `AZURE_OPENAI_DEPLOYMENT_NAME=<your-deployment>`, and embedding deployment name `AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME=<your-embedding-deployment>`. And fill in your Azure AI search key `SECRET_AZURE_SEARCH_KEY=<your-ai-search-key>` and endpoint `AZURE_SEARCH_ENDPOINT=<your-ai-search-endpoint>`.
{{/useAzureOpenAI}}
{{#useOpenAI}}
1. Do `npm install` and `npm run indexer:create -- <your-ai-search-key> <your-openai-api-key>` to create the my documents index. Once you're done using the sample it's good practice to delete the index. You can do so with the `npm run indexer:delete -- <your-ai-search-key>` command.
{{/useOpenAI}}
{{#useAzureOpenAI}}
1. Do `npm install` and `npm run indexer:create -- <your-ai-search-key> <your-azure-openai-api-key>` to create the my documents index. Once you're done using the sample it's good practice to delete the index. You can do so with the `npm run indexer:delete -- <your-ai-search-key>` command.
{{/useAzureOpenAI}}
1. Press F5 to start debugging which launches your app in Microsoft 365 Agents Playground using a web browser. Select `Debug in Microsoft 365 Agents Playground`.
1. You can send any message to get a response from the agent.

**Congratulations**! You are running an application that can now interact with users in Microsoft 365 Agents Playground:

![AI Search Bot](https://github.com/user-attachments/assets/464fe1b0-d8c6-4ecf-a410-8dde7d9ca9b3)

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
|`src/index.js`| Application entry point.|
|`src/config.js`| Defines the environment variables.|
|`src/app/app.js`| Main application code|
|`src/app/azureAISearchDataSource.js`| Defines the Azure AI search data source.|
|`src/indexers/data/*.md`| Raw text data sources.|
|`src/indexers/utils.js`| Basic index tools. |
|`src/indexers/setup.js`| A script to create index and upload documents. |
|`src/indexers/delete.js`| A script to delete index and documents. |

The following are Microsoft 365 Agents Toolkit specific project files. You can [visit a complete guide on Github](https://github.com/OfficeDev/TeamsFx/wiki/Teams-Toolkit-Visual-Studio-Code-v5-Guide#overview) to understand how Microsoft 365 Agents Toolkit works.

| File                                 | Contents                                           |
| - | - |
|`m365agents.yml`|This is the main Microsoft 365 Agents Toolkit project file. The project file defines two primary things:  Properties and configuration Stage definitions. |
|`m365agents.local.yml`|This overrides `m365agents.yml` with actions that enable local execution and debugging.|
|`m365agents.playground.yml`| This overrides `m365agents.yml` with actions that enable local execution and debugging in Microsoft 365 Agents Playground.|

## Extend the template

To extend the Basic AI Chatbot template with more AI capabilities, explore [Microsoft Teams SDK documentation](https://aka.ms/m365-agents-toolkit/teams-agent-extend-ai).

## Additional information and references

- [Microsoft 365 Agents Toolkit Documentations](https://docs.microsoft.com/microsoftteams/platform/toolkit/teams-toolkit-fundamentals)
- [Microsoft 365 Agents Toolkit CLI](https://aka.ms/teamsfx-toolkit-cli)
- [Microsoft 365 Agents Toolkit Samples](https://github.com/OfficeDev/TeamsFx-Samples){{/useFoundryProject}}{{#useFoundryProject}}# custom-copilot-rag-azure-ai-search

This agent uses the Microsoft Foundry project SDK and Responses API for model inference. It requires an existing Foundry project and model deployment; it does not create either resource.

## Local development

Use Node.js 22.12 or later and Microsoft 365 Agents Toolkit. Sign in with `az login --tenant <your-tenant>` and select the subscription containing your Foundry account. Local inference uses only `AzureCliCredential`, even when application credentials or model keys are present. Ask your Foundry administrator to grant the CLI user access.

Configure `FOUNDRY_PROJECT_ENDPOINT` (for example `https://account.services.ai.azure.com/api/projects/project`) and `FOUNDRY_MODEL_DEPLOYMENT_NAME` in the generated environment. Omitted values are collected before debugging. No OpenAI or Azure OpenAI model API key is needed. Press F5 and choose the existing debug target. For CLI debugging, see [Toolkit CLI setup](https://aka.ms/teamsfx-cli-debugging).

## Azure deployment and access

The deployed agent uses only `ManagedIdentityCredential`, selected by `RUNNING_ON_AZURE=1` and `FOUNDRY_MANAGED_IDENTITY_CLIENT_ID`. Channel authentication remains separate. Never replace the managed identity with a developer's credentials or a model key. Provisioning supports automatic access assignment when the deployer has assignment privileges, or explicit administrator-managed access. In administrator-managed mode, hosting can be provisioned while model access remains pending; complete the reported administrator handoff before inference. 401/403 errors require checking the selected identity, tenant, model deployment and access grants; new grants can take time to propagate.

The creation feature flag is not consulted by this generated application. Debugging and provisioning remain project-backed after the flag is turned off. Existing legacy projects are not migrated.

## Retrieval and embeddings

Set `FOUNDRY_EMBEDDING_DEPLOYMENT_NAME` to an embedding deployment in the same Foundry account. Embeddings use that account's `https://account.openai.azure.com/openai/v1/` resource endpoint with an Entra token provider, **not** the project endpoint. Both the local CLI user and deployed managed identity need the appropriate account-scoped embedding permission in addition to project inference access. No model-key fallback is used.

Azure AI Search configuration/authentication is unchanged: supply `AZURE_SEARCH_ENDPOINT` and the search key. Start debugging once to resolve `.localConfigs.playground`, then run `npm run indexer:create -- <your-ai-search-key>` in a terminal to create the sample index and upload its documents. Indexing uses the same explicit identity for embeddings. After using the sample, run `npm run indexer:delete -- <your-ai-search-key>` to remove the index. Answers retain per-user conversation history, AI metadata and source citations.
{{/useFoundryProject}}{{/useFoundryProject}}