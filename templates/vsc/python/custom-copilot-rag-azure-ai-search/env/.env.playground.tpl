{{#useFoundryProject}}# This file includes environment variables that can be committed to git. It's gitignored by default because it represents your local development environment.

# Built-in environment variables
TEAMSFX_ENV=playground

# Environment variables used by Microsoft 365 Agents Playground
TEAMSAPPTESTER_PORT=56150

FOUNDRY_PROJECT_ENDPOINT={{{foundryProjectEndpoint}}}
FOUNDRY_MODEL_DEPLOYMENT_NAME={{{foundryModelDeploymentName}}}
FOUNDRY_EMBEDDING_DEPLOYMENT_NAME={{{foundryEmbeddingDeploymentName}}}
{{/useFoundryProject}}{{^useFoundryProject}}# This file includes environment variables that can be committed to git. It's gitignored by default because it represents your local development environment.

# Built-in environment variables
TEAMSFX_ENV=playground

# Environment variables used by Microsoft 365 Agents Playground
TEAMSAPPTESTER_PORT=56150
{{/useFoundryProject}}