{{#useFoundryProject}}# A gitignored place holder file for local runtime configurations
CLIENT_ID=
CLIENT_SECRET=
FOUNDRY_PROJECT_ENDPOINT={{{foundryProjectEndpoint}}}
FOUNDRY_MODEL_DEPLOYMENT_NAME={{{foundryModelDeploymentName}}}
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
{{/useAzureOpenAI}}
{{/useFoundryProject}}