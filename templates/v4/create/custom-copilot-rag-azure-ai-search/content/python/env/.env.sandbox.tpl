{{#useFoundryProject}}# This file includes environment variables that can be committed to git. It's gitignored by default because it represents your local development environment.

# Built-in environment variables
TEAMSFX_ENV=sandbox
APP_NAME_SUFFIX=sandbox

# Generated during provision, you can also add your own variables.
BOT_ID=
{{#NewDeveloperPortalApis}}
APP_ID=
{{/NewDeveloperPortalApis}}
{{^NewDeveloperPortalApis}}
TEAMS_APP_ID=
{{/NewDeveloperPortalApis}}
TEAMS_APP_TENANT_ID=
BOT_DOMAIN=
BOT_ENDPOINT=

FOUNDRY_PROJECT_ENDPOINT={{{foundryProjectEndpoint}}}
FOUNDRY_MODEL_DEPLOYMENT_NAME={{{foundryModelDeploymentName}}}
FOUNDRY_EMBEDDING_DEPLOYMENT_NAME={{{foundryEmbeddingDeploymentName}}}
{{/useFoundryProject}}{{^useFoundryProject}}# This file includes environment variables that can be committed to git. It's gitignored by default because it represents your local development environment.

# Built-in environment variables
TEAMSFX_ENV=sandbox
APP_NAME_SUFFIX=sandbox

# Generated during provision, you can also add your own variables.
BOT_ID=
{{#NewDeveloperPortalApis}}
APP_ID=
{{/NewDeveloperPortalApis}}
{{^NewDeveloperPortalApis}}
TEAMS_APP_ID=
{{/NewDeveloperPortalApis}}
TEAMS_APP_TENANT_ID=
BOT_DOMAIN=
BOT_ENDPOINT={{/useFoundryProject}}