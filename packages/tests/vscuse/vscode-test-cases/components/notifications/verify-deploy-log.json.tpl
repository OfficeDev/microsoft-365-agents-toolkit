{
  "component": {
    "version": 1,
    "uiSurface": "notifications",
    "id": "verifyDeployLog",
    "parameters": ["instanceSuffix", "projectDir"]
  },
  "steps": [
    {
      "step_id": "step_verifyDeployLog_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/notifications/verify-deploy-completion.py",
        "args": [{{json:projectDir}}, "wait"],
        "show_script": true
      },
      "description": "Require a newly started Deploy's exact successful Toolkit execution summary within 900 seconds before checking its notification or opening remote preview.",
      "content_refs": [],
      "timeout": 930,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:notifications",
        "entry_state:deploy-triggered",
        "action:verify-deploy-log",
        "step_retry_timeout:0"
      ]
    }
  ]
}
