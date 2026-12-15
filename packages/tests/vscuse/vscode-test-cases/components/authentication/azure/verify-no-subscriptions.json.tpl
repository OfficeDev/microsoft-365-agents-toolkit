{
  "component": {
    "version": 1,
    "id": "verifyNoAzureSubscriptions",
    "parameters": ["instanceSuffix"]
  },
  "steps": [
    {
      "step_id": "step_verifyNoAzureSubscriptions_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/authentication/azure/verify-no-subscriptions.py",
        "args": [],
        "show_script": true
      },
      "description": "Authenticate the dedicated Azure user and verify that ARM returns zero accessible subscriptions without printing credentials or tokens.",
      "content_refs": [],
      "timeout": 180,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:authentication", "account:azure", "fixture:no-subscriptions"]
    }
  ]
}