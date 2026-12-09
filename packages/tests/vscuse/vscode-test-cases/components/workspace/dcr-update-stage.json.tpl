{
  "component": {
    "version": 1,
    "id": "dcrUpdateStage",
    "parameters": ["instanceSuffix", "scriptBase64", "phase"]
  },
  "steps": [
    {
      "step_id": "step_dcrUpdate_run_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/run-dcr-update-stage.py",
        "show_script": true,
        "args": [
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:scriptBase64}}"
        ]
      },
      "description": "Execute the fixed DCR update {{text:phase}} fixture and require a successful process exit. Helpers prepare files or read the service; only VS Code Provision performs the update.",
      "content_refs": [],
      "timeout": 240,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:dcr-update-stage",
        "dcr_update_phase:{{text:phase}}",
        "mcp_auth_mode:dcr",
        "step_retry_timeout:0"
      ]
    }
  ]
}
