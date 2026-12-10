{{#useFoundryProject}}{
  "$schema": "https://schema.management.azure.com/schemas/2015-01-01/deploymentParameters.json#",
  "contentVersion": "1.0.0.0",
  "parameters": {
    "resourceBaseName": {
      "value": "bot${{RESOURCE_SUFFIX}}"
    },
    "azureSearchKey": {
      "value": "${{SECRET_AZURE_SEARCH_KEY}}"
    },
    "azureSearchEndpoint": {
      "value": "${{AZURE_SEARCH_ENDPOINT}}"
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
    },
    "foundryEmbeddingDeploymentName": {
      "value": "${{FOUNDRY_EMBEDDING_DEPLOYMENT_NAME}}"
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
    {{#useAzureOpenAI}}
    "azureOpenaiKey": {
      "value": "${{SECRET_AZURE_OPENAI_API_KEY}}"
    },
    "azureOpenaiModelDeploymentName" : {
      "value": "${{AZURE_OPENAI_DEPLOYMENT_NAME}}"
    },
    "azureOpenaiEndpoint" : {
      "value": "${{AZURE_OPENAI_ENDPOINT}}"
    },
    "azureOpenaiEmbeddingDeployment" : {
      "value": "${{AZURE_OPENAI_EMBEDDING_DEPLOYMENT}}"
    },
    {{/useAzureOpenAI}}
    {{#useOpenAI}}
    "openaiKey": {
      "value": "${{SECRET_OPENAI_API_KEY}}"
    },
    {{/useOpenAI}}
    "azureSearchKey": {
      "value": "${{SECRET_AZURE_SEARCH_KEY}}"
    },
    "azureSearchEndpoint": {
      "value": "${{AZURE_SEARCH_ENDPOINT}}"
    },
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