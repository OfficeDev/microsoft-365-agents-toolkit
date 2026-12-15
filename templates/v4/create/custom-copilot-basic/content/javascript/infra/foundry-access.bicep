targetScope = 'resourceGroup'

param accountName string
param projectName string
param principalId string
param accountScope bool = false

var foundryUserRole = subscriptionResourceId('Microsoft.Authorization/roleDefinitions', '53ca6127-db72-4b80-b1b0-d745d6d5456d')

resource account 'Microsoft.CognitiveServices/accounts@2025-06-01' existing = {
  name: accountName
}

resource project 'Microsoft.CognitiveServices/accounts/projects@2025-06-01' existing = {
  parent: account
  name: projectName
}

resource projectAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = if (!accountScope) {
  name: guid(project.id, principalId, foundryUserRole)
  scope: project
  properties: {
    principalId: principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: foundryUserRole
  }
}

// Embeddings use the same account's resource endpoint, outside the project route.
resource accountAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = if (accountScope) {
  name: guid(account.id, principalId, foundryUserRole)
  scope: account
  properties: {
    principalId: principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: foundryUserRole
  }
}
