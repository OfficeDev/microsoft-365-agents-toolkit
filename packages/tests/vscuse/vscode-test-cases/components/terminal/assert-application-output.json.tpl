{
  "component": {
    "version": 1,
    "id": "applicationTerminal",
    "parameters": ["instanceSuffix", "requestOutput", "expectedText"]
  },
  "steps": [
    {
      "step_id": "step_applicationTerminal_waitForRequest_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the focused VS Code integrated terminal is the running application's Python Debug Console for src/app.py and visibly contains new application output from the Teams request just sent: {{text:requestOutput}}. Startup logs, an earlier request, a shell command, or echoed text do not count.",
      "content_refs": [],
      "timeout": 120,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:terminal",
        "action:wait-application-request",
        "step_retry_timeout: 120"
      ]
    },
    {
      "step_id": "step_applicationTerminal_assertDiagnostic_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the running application's Python Debug Console visibly contains this exact application-emitted diagnostic prefix after the new request output {{text:requestOutput}}: {{text:expectedText}}. Require the complete literal prefix, allowing visual line wrapping only. Do not accept echoed or mocked text, stale output, a generic status code, input validation, a chat error, or a Search configuration error. Do not transcribe any credential suffix.",
      "content_refs": [],
      "timeout": 120,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_applicationTerminal_waitForRequest_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:terminal",
        "action:assert-application-diagnostic",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
