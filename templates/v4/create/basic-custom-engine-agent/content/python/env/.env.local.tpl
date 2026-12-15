{{#useFoundryProject}}# This file includes environment variables that can be committed to git. It's gitignored by default because it represents your local development environment.

# Built-in environment variables
TEAMSFX_ENV=local
APP_NAME_SUFFIX=local

# Generated during provision, you can also add your own variables.
BOT_ID=
{{#NewDeveloperPortalApis}}
APP_ID=
{{/NewDeveloperPortalApis}}
{{^NewDeveloperPortalApis}}
TEAMS_APP_ID=
{{/NewDeveloperPortalApis}}
CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTID=
CONNECTIONS__SERVICE_CONNECTION__SETTINGS__AUTHTYPE=
CONNECTIONS__SERVICE_CONNECTION__SETTINGS__TENANTID=
TEAMS_APP_TENANT_ID=
BOT_DOMAIN=
BOT_ENDPOINT=

FOUNDRY_PROJECT_ENDPOINT={{{foundryProjectEndpoint}}}
FOUNDRY_MODEL_DEPLOYMENT_NAME={{{foundryModelDeploymentName}}}
{{/useFoundryProject}}{{^useFoundryProject}}# This file includes environment variables that can be committed to git. It's gitignored by default because it represents your local development environment.

# Built-in environment variables
TEAMSFX_ENV=local
APP_NAME_SUFFIX=local

# Generated during provision, you can also add your own variables.
BOT_ID=
{{#NewDeveloperPortalApis}}
APP_ID=
{{/NewDeveloperPortalApis}}
{{^NewDeveloperPortalApis}}
TEAMS_APP_ID=
{{/NewDeveloperPortalApis}}
CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTID=
CONNECTIONS__SERVICE_CONNECTION__SETTINGS__AUTHTYPE=
CONNECTIONS__SERVICE_CONNECTION__SETTINGS__TENANTID=
TEAMS_APP_TENANT_ID=
BOT_DOMAIN=
BOT_ENDPOINT={{/useFoundryProject}}