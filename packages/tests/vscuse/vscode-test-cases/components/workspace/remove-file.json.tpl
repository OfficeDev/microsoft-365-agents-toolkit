{
  "component": {
    "version": 1,
    "id": "removeWorkspaceFile",
    "parameters": ["instanceSuffix", "relativePath"]
  },
  "steps": [
    {
      "step_id": "step_removeWorkspaceFile_remove_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/update-workspace-config.py",
        "args": [
          "remove-file",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:relativePath}}"
        ],
        "show_script": true
      },
      "description": "Remove {{text:relativePath}} from the generated project so a later operation can be observed recreating it.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:remove-file",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
