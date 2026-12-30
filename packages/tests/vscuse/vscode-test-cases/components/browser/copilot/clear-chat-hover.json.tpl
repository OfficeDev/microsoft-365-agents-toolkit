{
  "component": {
    "version": 1,
    "id": "clearCopilotChatHover",
    "parameters": ["instanceSuffix", "debugPort", "environment", "message"]
  },
  "steps": [
    {
      "step_id": "step_clearCopilotChatHover_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/browser/copilot/add-if-offered.py",
        "args": [
          "{{text:debugPort}}",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}/appPackage/build/manifest.{{text:environment}}.json",
          "clear-chat-hover",
          "{{text:message}}"
        ],
        "show_script": true
      },
      "description": "Dismiss only a verified Get the Copilot mobile app promotion if present, then move the pointer to the measured visible composer in the owned current-turn chat without clicking chat controls, navigating or editing messages.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:browser",
        "host_surface:copilot",
        "action:clear-chat-hover",
        "step_retry_timeout:30"
      ]
    }
  ]
}
