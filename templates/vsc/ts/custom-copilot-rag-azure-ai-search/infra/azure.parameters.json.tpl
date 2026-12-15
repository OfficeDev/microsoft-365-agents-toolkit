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
      "value": "B1"
    },
    "botDisplayName": {
      "value": "{{appName}}"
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
    "azureOpenAIDeploymentName": {
      "value": "${{AZURE_OPENAI_DEPLOYMENT_NAME}}"
    },
    "azureOpenAIEmbeddingDeploymentName": {
      "value": "${{AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME}}"
    },
    {{/useAzureOpenAI}}
    "azureSearchKey": {
      "value": "${{SECRET_AZURE_SEARCH_KEY}}"
    },
    "azureSearchEndpoint": {
      "value": "${{AZURE_SEARCH_ENDPOINT}}"
    },
    "webAppSKU": {
      "value": "B1"
    },
    "botDisplayName": {
      "value": "{{appName}}"
    }
  }
}{{/useFoundryProject}}