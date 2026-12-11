{
  "component": {
    "version": 1,
    "id": "setWorkflowVersion",
    "parameters": ["instanceSuffix", "workflowVersion"]
  },
  "steps": [
    {
      "step_id": "step_setWorkflowVersion_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/update-workspace-config.py",
        "args": [
          "workflow-version",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:workflowVersion}}"
        ],
        "show_script": true
      },
      "description": "Replace the top-level version in m365agents.yml with {{text:workflowVersion}}, convert its publish actions to the legacy share shape, and verify the written workflow.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:workflow-version",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
