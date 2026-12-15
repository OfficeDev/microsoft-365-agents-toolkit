{
  "component": {
    "version": 1,
    "id": "setRemoteEnvironmentVariable",
    "parameters": ["instanceSuffix", "variableName", "variableValue"]
  },
  "steps": [
    {
      "step_id": "step_setRemoteEnvironmentVariable_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/update-workspace-config.py",
        "args": [
          "remote-env",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:variableName}}",
          "{{text:variableValue}}"
        ],
        "show_script": true
      },
      "description": "Add {{text:variableName}} to the generated App Service appSettings in infra/azure.bicep and verify the saved entry.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:remote-environment",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
