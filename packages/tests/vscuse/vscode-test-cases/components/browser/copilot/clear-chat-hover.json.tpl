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
      "description": "Move the pointer to the measured visible composer in the owned Copilot chat after the current message is sent, dismissing hover popups without clicking, navigating or editing messages.",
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
