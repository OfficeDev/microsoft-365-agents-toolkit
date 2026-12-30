{
  "component": {
    "version": 1,
    "uiSurface": "notifications",
    "id": "checkpointDeployLog",
    "parameters": ["instanceSuffix", "projectDir"]
  },
  "steps": [
    {
      "step_id": "step_checkpointDeployLog_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/notifications/verify-deploy-completion.py",
        "args": [{{json:projectDir}}, "capture"],
        "show_script": true
      },
      "description": "Capture current Toolkit log positions before starting Deploy, without recording log contents.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:notifications",
        "entry_state:project-ready-before-deploy",
        "action:checkpoint-deploy-log",
        "step_retry_timeout:0"
      ]
    }
  ]
}
