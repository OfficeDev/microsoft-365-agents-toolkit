{
  "component": {
    "version": 1,
    "id": "checkWorkspaceFiles",
    "parameters": ["instanceSuffix", "scriptArgs"]
  },
  "steps": [
    {
      "step_id": "step_checkWorkspaceFiles_verify_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/checks/verify-workspace-files.py",
        "args": {{json:scriptArgs}},
        "show_script": true
      },
      "description": "Verify project-relative workspace file assertions in the generated project without logging file contents.",
      "content_refs": [],
      "timeout": 150,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:checks", "assertion:file", "step_retry_timeout:120"]
    }
  ]
}
