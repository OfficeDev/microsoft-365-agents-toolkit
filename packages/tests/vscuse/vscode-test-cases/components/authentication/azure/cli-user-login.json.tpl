{
  "component": {
    "version": 1,
    "id": "foundryCliUserLogin",
    "parameters": ["instanceSuffix", "accountName", "tenantId"]
  },
  "steps": [
    {
      "step_id": "step_foundryCliUserLogin_verify_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/authentication/azure/cli-user-login.py",
        "args": [
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:accountName}}",
          "{{text:tenantId}}"
        ],
        "show_script": true
      },
      "description": "Authenticate the intended Foundry Azure CLI user inside the app container and verify its account and tenant before debugging. Passwords are read only from the scoped environment.",
      "content_refs": [],
      "timeout": 150,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:authentication",
        "authentication:azure-cli-user",
        "app_auth:foundry-cli-user",
        "step_retry_timeout:0"
      ]
    }
  ]
}
