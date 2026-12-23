{
  "component": {
    "version": 1,
    "id": "assertCurrentTurnReply",
    "parameters": ["instanceSuffix", "message"]
  },
  "steps": [
    {
      "step_id": "step_assertCurrentTurnReply_assert_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the active agent conversation shows the current user message \"{{text:message}}\", followed by a newer, completed, non-empty assistant response associated with that same message. The fixed startup greeting alone is not sufficient. The message composer is ready for the next turn and no response-generation indicator is visible.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:browser",
        "action:assert-current-turn-reply",
        "entry_state:reply-complete",
        "step_retry_timeout:120"
      ]
    }
  ]
}
