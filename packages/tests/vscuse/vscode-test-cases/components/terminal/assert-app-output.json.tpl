{
  "component": {
    "version": 1,
    "id": "appTerminal",
    "parameters": ["instanceSuffix", "expectedText"]
  },
  "steps": [
    {
      "step_id": "step_appTerminal_assertSelected_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the VS Code integrated TERMINAL tab is active, not Output or Debug Console. Its selected terminal is Python Debug Console running the current project's src/app.py under Start Python, with the application's server output visible; a task, provisioning, login or Search terminal is not acceptable.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:terminal", "step_retry_timeout: 30"]
    },
    {
      "step_id": "step_appTerminal_waitForRequest_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the selected application's integrated Terminal visibly contains fresh output from the Teams request just sent, including \"Existing messages before sending to prompt:\". Wait for that request's output; a successful chat reply is not required.",
      "content_refs": [],
      "timeout": 120,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_appTerminal_assertSelected_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:terminal", "step_retry_timeout: 120"]
    },
    {
      "step_id": "step_appTerminal_assertDiagnostic_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the running application's integrated Terminal, not Output or Debug Console, visibly contains the application-emitted diagnostic prefix \"{{text:expectedText}}\" from the Teams request just sent. Match only through the word provided; do not require or disclose trailing credential text or JSON closing punctuation. A generic 401, a chat error, blank-key validation, echoed text, or a provisioning, login or Search error does not satisfy this assertion. Never type or echo the expected diagnostic into the terminal, manufacture it, or skip this assertion. If another error appears or this prefix never appears, report the blocker without displaying secrets and fail.",
      "content_refs": [],
      "timeout": 120,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_appTerminal_waitForRequest_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:terminal",
        "expectation:application-diagnostic",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
