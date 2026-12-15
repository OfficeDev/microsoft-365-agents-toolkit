{{#useFoundryProject}}# yaml-language-server: $schema=https://aka.ms/m365-agents-toolkits/v1.14/yaml.schema.json
# Visit https://aka.ms/teamsfx-v5.0-guide for details on this file
# Visit https://aka.ms/teamsfx-actions for details on actions
version: v1.14

deploy:
  - uses: file/createOrUpdateEnvironmentFile
    name: Resolve Foundry project configuration
    with:
      foundryProject: true
      target: ./.foundryConfigs.${{TEAMSFX_ENV}}
      envs:
        FOUNDRY_PROJECT_ENDPOINT: ${{FOUNDRY_PROJECT_ENDPOINT}}
        FOUNDRY_MODEL_DEPLOYMENT_NAME: ${{FOUNDRY_MODEL_DEPLOYMENT_NAME}}
        FOUNDRY_EMBEDDING_DEPLOYMENT_NAME: ${{FOUNDRY_EMBEDDING_DEPLOYMENT_NAME}}
  - uses: foundry/prepare
    with:
      target: local
      projectEndpoint: ${{FOUNDRY_PROJECT_ENDPOINT}}
      modelDeploymentName: ${{FOUNDRY_MODEL_DEPLOYMENT_NAME}}
      embeddingDeploymentName: ${{FOUNDRY_EMBEDDING_DEPLOYMENT_NAME}}
    writeToEnvironmentFile:
      FOUNDRY_PROJECT_ENDPOINT: FOUNDRY_PROJECT_ENDPOINT
      FOUNDRY_MODEL_DEPLOYMENT_NAME: FOUNDRY_MODEL_DEPLOYMENT_NAME
      FOUNDRY_EMBEDDING_DEPLOYMENT_NAME: FOUNDRY_EMBEDDING_DEPLOYMENT_NAME

  # Install development tool(s)
  - uses: devTool/install
    with:
      testTool:
        version: ~0.2.1
        symlinkDir: ./devTools/playground

  # Run npm command
  - uses: cli/runNpmCommand
    with:
      args: install

  # Generate runtime environment variables
  - uses: file/createOrUpdateEnvironmentFile
    with:
      foundryProject: true
      target: ./.localConfigs.playground
      envs:

        FOUNDRY_PROJECT_ENDPOINT: ${{FOUNDRY_PROJECT_ENDPOINT}}
        FOUNDRY_MODEL_DEPLOYMENT_NAME: ${{FOUNDRY_MODEL_DEPLOYMENT_NAME}}
        FOUNDRY_EMBEDDING_DEPLOYMENT_NAME: ${{FOUNDRY_EMBEDDING_DEPLOYMENT_NAME}}
        RUNNING_ON_AZURE: "0"


        AZURE_SEARCH_KEY: ${{SECRET_AZURE_SEARCH_KEY}}
        AZURE_SEARCH_ENDPOINT: ${{AZURE_SEARCH_ENDPOINT}}
{{/useFoundryProject}}{{^useFoundryProject}}# yaml-language-server: $schema=https://aka.ms/m365-agents-toolkits/v1.11/yaml.schema.json
# Visit https://aka.ms/teamsfx-v5.0-guide for details on this file
# Visit https://aka.ms/teamsfx-actions for details on actions
version: v1.11

deploy:
  # Install development tool(s)
  - uses: devTool/install
    with:
      testTool:
        version: ~0.2.1
        symlinkDir: ./devTools/playground

  # Run npm command
  - uses: cli/runNpmCommand
    with:
      args: install

  # Generate runtime environment variables
  - uses: file/createOrUpdateEnvironmentFile
    with:
      target: ./.localConfigs.playground
      envs:
        {{#useOpenAI}}
        OPENAI_API_KEY: ${{SECRET_OPENAI_API_KEY}}
        {{/useOpenAI}}
        {{#useAzureOpenAI}}
        AZURE_OPENAI_API_KEY: ${{SECRET_AZURE_OPENAI_API_KEY}}
        AZURE_OPENAI_ENDPOINT: ${{AZURE_OPENAI_ENDPOINT}}
        AZURE_OPENAI_DEPLOYMENT_NAME: ${{AZURE_OPENAI_DEPLOYMENT_NAME}}
        AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME: ${{AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME}}
        {{/useAzureOpenAI}}
        AZURE_SEARCH_KEY: ${{SECRET_AZURE_SEARCH_KEY}}
        AZURE_SEARCH_ENDPOINT: ${{AZURE_SEARCH_ENDPOINT}}
{{/useFoundryProject}}