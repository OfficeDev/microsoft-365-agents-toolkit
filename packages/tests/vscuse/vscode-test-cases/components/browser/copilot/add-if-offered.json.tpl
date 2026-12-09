{
  "component": {
    "version": 1,
    "uiSurface": "browser",
    "hostSurface": "copilot",
    "id": "addAgentIfOffered",
    "parameters": ["instanceSuffix", "debugPort", "environment"]
  },
  "steps": [
    {
      "step_id": "step_addAgentIfOffered_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/browser/copilot/add-if-offered.py",
        "args": [
          "{{text:debugPort}}",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}/appPackage/build/manifest.{{text:environment}}.json"
        ],
        "show_script": true
      },
      "description": "Handle Add/Open if offered for the agent named by the built manifest. Chat readiness is checked next.",
      "content_refs": [],
      "timeout": 40,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:browser", "host_surface:copilot", "action:add-agent-if-offered", "step_retry_timeout: 0"]
    }
  ]
}
