{
  "component": {
    "version": 1,
    "id": "setLocalEnvironmentVariable",
    "parameters": ["instanceSuffix", "variableName", "variableValue"]
  },
  "steps": [
    {
      "step_id": "step_setLocalEnvironmentVariable_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/update-workspace-config.py",
        "args": [
          "local-env",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:variableName}}",
          "{{text:variableValue}}"
        ],
        "show_script": true
      },
      "description": "Set {{text:variableName}} in the envs mapping that m365agents.local.yml writes into the project's runtime environment file and verify the saved entry.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:local-environment",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
