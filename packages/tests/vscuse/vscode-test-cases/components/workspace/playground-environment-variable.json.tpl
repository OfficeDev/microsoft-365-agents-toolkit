{
  "component": {
    "version": 1,
    "id": "setPlaygroundEnvironmentVariable",
    "parameters": ["instanceSuffix", "variableName", "variableValue"]
  },
  "steps": [
    {
      "step_id": "step_setPlaygroundEnvironmentVariable_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/update-workspace-config.py",
        "args": [
          "playground-env",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:variableName}}",
          "{{text:variableValue}}"
        ],
        "show_script": true
      },
      "description": "Set {{text:variableName}} in the envs mapping that m365agents.playground.yml writes into .localConfigs.playground and verify the saved entry.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:playground-environment",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
