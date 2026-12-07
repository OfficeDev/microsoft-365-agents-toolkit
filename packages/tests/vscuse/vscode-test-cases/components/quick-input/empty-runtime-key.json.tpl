{
  "component": {
    "version": 1,
    "id": "emptyRuntimeKey",
    "parameters": ["instanceSuffix"]
  },
  "steps": [
    {
      "step_id": "step_emptyRuntimeKey_assertQuestion_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the active prompt titled OpenAI Key is visible and its text input is empty.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:quick-input",
        "answer_type:text",
        "step_retry_timeout: 180"
      ]
    },
    {
      "step_id": "step_emptyRuntimeKey_confirm_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": { "key": "enter" },
      "description": "Press Enter with the OpenAI Key input empty. Do not enter a key, placeholder credential, or any runner credential.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_emptyRuntimeKey_assertQuestion_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:quick-input", "answer_type:text"]
    },
    {
      "step_id": "step_emptyRuntimeKey_assertAccepted_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the OpenAI Key prompt has closed after empty submission and launch has advanced. If the prompt remains with \"OpenAI key cannot be empty.\" or another required-input diagnostic, report that exact blocker and fail; it is not the expected application 401 and no credential may be supplied to bypass it.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_emptyRuntimeKey_confirm_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:quick-input",
        "expectation:no-key-launch",
        "step_retry_timeout: 30"
      ]
    }
  ]
}
