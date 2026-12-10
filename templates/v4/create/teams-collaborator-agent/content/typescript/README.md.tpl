{{#useFoundryProject}}# Teams Collaborator Agent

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

## Collaboration capabilities

The manager delegates to the existing summarization, task and conversation-search
capabilities. Local conversation storage and deployed SQL configuration remain
separate prerequisites; Foundry access does not configure the database.

## References

- [Foundry SDK and endpoint selection](https://learn.microsoft.com/azure/foundry/how-to/develop/sdk-overview)
- [Foundry role-based access](https://learn.microsoft.com/azure/foundry/concepts/rbac-foundry)
{{/useFoundryProject}}{{^useFoundryProject}}{{^useFoundryProject}}# Collaborator Agent for Microsoft Teams

This intelligent collaboration assistant is built with the [Microsoft Teams SDK](https://aka.ms/teams-ai-library-v2), and showcases how to create a sophisticated bot that can analyze conversations, manage tasks, and search through chat history using advanced AI capabilities and natural language processing.

This agent can listen to all messages in a group chat (even without being @mentioned) using RSC (Resource Specific Control) permissions defined in [App Manifest](appPackage/manifest.json). For more details, see the documentation [RSC Documentation](https://learn.microsoft.com/en-us/microsoftteams/platform/graph-api/rsc/resource-specific-consent).

## Key Features

- 📋 **Intelligent Summarization** - Analyze conversations and provide structured summaries with proper participant attribution and topic identification
- ✅ **Action Items** - Automatically identify and create action items from team discussions with smart assignment
- 🔍 **Conversation Search** - Search through chat history using natural language queries with time-based filtering and deep linking to original messages

## Adding Custom Capabilities

Adding your own capabilities only requires a few steps:

1. Copy the template folder under capabilities [template](src\capabilities\template\template.ts)
2. Customize your capability to do what you want (helpful to look at existing capabilities)
3. Make sure to create a CapabilityDefinition at the bottom of your main file
4. Register your capability by importing the CapabilityDefinition and adding to the definition list in [registry](src\capabilities\registry.ts)
5. The manager will automatically be instantiated with the capability you defined!

## Agent Architecture

![architecture](./img/architecture.png)

## Flow of the Agent

![flow](./img/flow.png)

If Collab Agent is added to a groupchat or private message, it will always listen and log each message to its database. The messages are stored in an SQLite DB by the conversation ID of the given conversation. 
The agent will respond whenever @mentioned in groupchats and will always respond in 1-on-1 messages. When the agent responds, the request is first passed through a manger prompt.
This manager may route to a capability based on the request--this capability returns its result back to the manager where it will be passed back to the user.

## Running the Sample

### Prerequisites

- [Node.js](https://nodejs.org/) version 22
- [npm](https://www.npmjs.com/) (comes with Node.js)
- [Microsoft 365 Agents Toolkit](https://marketplace.visualstudio.com/items?itemName=TeamsDevApp.ms-teams-vscode-extension) for Visual Studio Code
- [Visual Studio Code](https://code.visualstudio.com/)
- A Microsoft Teams account with the ability to upload custom apps
- Azure OpenAI resource with GPT-4 deployment

### Environment Variables

Update the `.env.*.user` file with your configuration:
  - `SECRET_AZURE_OPENAI_API_KEY`: Your Azure OpenAI API key
  - `AZURE_OPENAI_ENDPOINT`: Your Azure OpenAI endpoint URL
  - `AZURE_OPENAI_DEPLOYMENT_NAME`: Your GPT-4 model deployment name

### Running the Bot

> For local debugging using Microsoft 365 Agents Toolkit CLI, you need to do some extra steps described in [Set up your Microsoft 365 Agents Toolkit CLI for local debugging](https://aka.ms/teamsfx-cli-debugging).

1. First, select the Microsoft 365 Agents Toolkit icon on the left in the VS Code toolbar.
2. Press F5 to start debugging which launches your app in Microsoft 365 Agents Playground using a web browser. Select `Debug in Microsoft 365 Agents Playground`.
3. The browser will pop up to open Microsoft 365 Agents Playground.
4. You will receive a welcome message from the agent, and you can send anything to the agent to get an response.
5. @mention the bot in any conversation to start using its capabilities!

#### Sample Questions

You can ask the Collaborator agent questions like:

**Summarization:**
- "@Collaborator summarize yesterday's discussion"
- "@Collaborator what were the main topics from last week?"
- "@Collaborator give me an overview of recent messages"

**Action Items:**
- "@Collaborator find action items from the past 3 days"
- "@Collaborator create a task to review the proposal by Friday"
- "@Collaborator what tasks are assigned to me?"

**Search:**
- "@Collaborator find messages about the project deadline"
- "@Collaborator search for conversations between Alice and Bob"
- "@Collaborator locate discussions from this morning about the budget"

## Architecture

The Collaborator agent uses a sophisticated multi-capability architecture:

- **Manager**: Coordinates between specialized capabilities and handles natural language time parsing
- **Summarizer**: Analyzes conversation content and provides structured summaries
- **Action Items**: Identifies tasks, manages assignments, and tracks completion
- **Search**: Performs semantic search across conversation history with citation support
- **Context Management**: Global message context handling for concurrent request support

## Deployment

The agent can be deployed to Azure App Service for production use. See following documentation for detailed instructions on setting up Azure resources and configuring the production environment.
- Host your app in Azure by [provision cloud resources](https://learn.microsoft.com/microsoftteams/platform/toolkit/provision) and [deploy the code to cloud](https://learn.microsoft.com/microsoftteams/platform/toolkit/deploy)
- Azure SQL Database is used to store data, you can set admin password in `env/.env.dev.user`.

If you are trying to local debug / preview deployed version, then either of the two conditions must be met as a min-bar:
1. The user doing the operation should be an admin in the org.
2. The Entra app ID specified in webAppInfo.Id must be homed in the same tenant.
{{/useFoundryProject}}{{#useFoundryProject}}# teams-collaborator-agent

This agent uses the Microsoft Foundry project SDK and Responses API for model inference. It requires an existing Foundry project and model deployment; it does not create either resource.

## Local development

Use Node.js 22.12 or later and Microsoft 365 Agents Toolkit. Sign in with `az login --tenant <your-tenant>` and select the subscription containing your Foundry account. Local inference uses only `AzureCliCredential`, even when application credentials or model keys are present. Ask your Foundry administrator to grant the CLI user access.

Configure `FOUNDRY_PROJECT_ENDPOINT` (for example `https://account.services.ai.azure.com/api/projects/project`) and `FOUNDRY_MODEL_DEPLOYMENT_NAME` in the generated environment. Omitted values are collected before debugging. No OpenAI or Azure OpenAI model API key is needed. Press F5 and choose the existing debug target. For CLI debugging, see [Toolkit CLI setup](https://aka.ms/teamsfx-cli-debugging).

## Azure deployment and access

The deployed agent uses only `ManagedIdentityCredential`, selected by `RUNNING_ON_AZURE=1` and `FOUNDRY_MANAGED_IDENTITY_CLIENT_ID`. Channel authentication remains separate. Never replace the managed identity with a developer's credentials or a model key. Provisioning supports automatic access assignment when the deployer has assignment privileges, or explicit administrator-managed access. In administrator-managed mode, hosting can be provisioned while model access remains pending; complete the reported administrator handoff before inference. 401/403 errors require checking the selected identity, tenant, model deployment and access grants; new grants can take time to propagate.

The creation feature flag is not consulted by this generated application. Debugging and provisioning remain project-backed after the flag is turned off. Existing legacy projects are not migrated.

## Collaboration capabilities

The agent records messages by conversation in SQLite locally or Azure SQL in Azure, responds in personal chats and when mentioned in a group, and retains message feedback. The manager delegates through native Responses function tools to summarization, action-item extraction and message search. Time filters, history clearing, participant attribution, citations and Teams deep links are retained. Database configuration is unchanged; provide the generated SQL configuration for Azure hosting.

Try `summarize yesterday's discussion`, `find action items from the past 3 days`, or `find Alice's launch message`. To extend the agent, copy `src/capabilities/template`, implement its `processRequest` using `generateResponse` and local tool definitions, then register its `CapabilityDefinition` in `src/capabilities/registry.ts`. No deprecated Teams AI prompt wrapper is required.
{{/useFoundryProject}}{{/useFoundryProject}}