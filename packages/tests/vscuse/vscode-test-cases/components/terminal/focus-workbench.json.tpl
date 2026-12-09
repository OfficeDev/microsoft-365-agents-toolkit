{
  "component": {
    "version": 1,
    "id": "focusApplicationTerminal",
    "parameters": ["instanceSuffix"]
  },
  "steps": [
    {
      "step_id": "step_focusApplicationTerminal_switchWindow_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "keyboard_shortcut",
      "parameters": { "keys": "alt+tab" },
      "description": "Switch from the Teams browser to the running application's Visual Studio Code window.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:terminal", "action:focus-application"]
    },
    {
      "step_id": "step_focusApplicationTerminal_assertWorkbench_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the foreground window is Visual Studio Code with the generated application's workspace and an active debug session, not the Teams browser.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_focusApplicationTerminal_switchWindow_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:terminal", "step_retry_timeout: 30"]
    }
  ]
}
