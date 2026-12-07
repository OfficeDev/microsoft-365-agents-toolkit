{
  "component": {
    "version": 1,
    "id": "focusAppWorkbench",
    "parameters": ["instanceSuffix"]
  },
  "steps": [
    {
      "step_id": "step_focusAppWorkbench_switch_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "keyboard_shortcut",
      "parameters": { "keys": "alt+tab" },
      "description": "Switch from the Teams browser back to the VS Code window running the application, without closing the browser or stopping debugging.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:terminal"]
    },
    {
      "step_id": "step_focusAppWorkbench_assert_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion VS Code is the foreground window with the current application's project open and debugging still running. No provisioning, sign-in or required-input prompt blocks the workbench; report any such prompt's diagnostic as a blocker without displaying secrets, not as the expected application 401.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_focusAppWorkbench_switch_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:terminal", "step_retry_timeout: 30"]
    }
  ]
}
