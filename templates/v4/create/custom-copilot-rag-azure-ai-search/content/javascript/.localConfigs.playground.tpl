{{#useFoundryProject}}# A gitignored place holder file for local runtime configurations
CLIENT_ID=
CLIENT_SECRET=


AZURE_SEARCH_KEY=
AZURE_SEARCH_ENDPOINT=
FOUNDRY_PROJECT_ENDPOINT={{{foundryProjectEndpoint}}}
FOUNDRY_MODEL_DEPLOYMENT_NAME={{{foundryModelDeploymentName}}}
FOUNDRY_EMBEDDING_DEPLOYMENT_NAME={{{foundryEmbeddingDeploymentName}}}
RUNNING_ON_AZURE=0
{{/useFoundryProject}}{{^useFoundryProject}}# A gitignored place holder file for local runtime configurations
CLIENT_ID=
CLIENT_SECRET=
{{#useOpenAI}}
OPENAI_API_KEY=
{{/useOpenAI}}
{{#useAzureOpenAI}}
AZURE_OPENAI_API_KEY=
AZURE_OPENAI_ENDPOINT=
AZURE_OPENAI_DEPLOYMENT_NAME=
AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME=
{{/useAzureOpenAI}}
AZURE_SEARCH_KEY=
AZURE_SEARCH_ENDPOINT=
{{/useFoundryProject}}