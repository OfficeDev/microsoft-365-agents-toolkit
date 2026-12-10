{{#useFoundryProject}}{
  "$schema": "https://schema.management.azure.com/schemas/2015-01-01/deploymentParameters.json#",
  "contentVersion": "1.0.0.0",
  "parameters": {
    "resourceBaseName": {
      "value": "bot${{RESOURCE_SUFFIX}}"
    },
    "webAppSKU": {
      "value": "B3"
    },
    "botDisplayName": {
      "value": "{{appName}}"
    },
    "linuxFxVersion": {
      "value": "PYTHON|3.12"
    },
    "foundryProjectEndpoint": {
      "value": "${{FOUNDRY_PROJECT_ENDPOINT}}"
    },
    "foundryModelDeploymentName": {
      "value": "${{FOUNDRY_MODEL_DEPLOYMENT_NAME}}"
    },
    "foundryProjectResourceId": {
      "value": "${{FOUNDRY_PROJECT_RESOURCE_ID}}"
    },
    "foundryManageRoleAssignments": {
      "value": "${{FOUNDRY_MANAGE_ROLE_ASSIGNMENTS}}"
    }
  }
}
{{/useFoundryProject}}{{^useFoundryProject}}{
  "$schema": "https://schema.management.azure.com/schemas/2015-01-01/deploymentParameters.json#",
  "contentVersion": "1.0.0.0",
  "parameters": {
    "resourceBaseName": {
      "value": "bot${{RESOURCE_SUFFIX}}"
    },
    {{#useOpenAI}}
    "openAIKey": {
      "value": "${{SECRET_OPENAI_API_KEY}}"
    },
    {{/useOpenAI}}
    {{#useAzureOpenAI}}
    "azureOpenAIKey": {
      "value": "${{SECRET_AZURE_OPENAI_API_KEY}}"
    },
    "azureOpenAIEndpoint": {
      "value": "${{AZURE_OPENAI_ENDPOINT}}"
    },
    "azureOpenAIDeployment": {
      "value": "${{AZURE_OPENAI_DEPLOYMENT_NAME}}"
    },
    {{/useAzureOpenAI}}
    "webAppSKU": {
      "value": "B3"
    },
    "botDisplayName": {
      "value": "{{appName}}"
    },
    "linuxFxVersion": {
      "value": "PYTHON|3.12"
    }
  }
}{{/useFoundryProject}}