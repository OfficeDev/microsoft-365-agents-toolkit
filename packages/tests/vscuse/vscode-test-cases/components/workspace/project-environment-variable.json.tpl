{
  "component": {
    "version": 1,
    "id": "setProjectEnvironmentVariable",
    "parameters": ["instanceSuffix", "variableName", "variableValue"]
  },
  "steps": [
    {
      "step_id": "step_setProjectEnvironmentVariable_assertUpdated_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/set-project-environment.py",
        "args": [
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:variableName}}",
          "{{text:variableValue}}"
        ],
        "show_script": true
      },
      "description": "Set {{text:variableName}} in the dev project environment and verify the saved entry.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    }
  ]
}
