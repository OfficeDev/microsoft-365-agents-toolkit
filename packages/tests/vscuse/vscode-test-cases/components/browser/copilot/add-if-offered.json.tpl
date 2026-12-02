{
  "component": {
    "version": 1,
    "uiSurface": "browser",
    "hostSurface": "copilot",
    "id": "addAgentIfOffered",
    "parameters": ["instanceSuffix", "scriptBase64", "debugPort", "environment"]
  },
  "steps": [
    {
      "step_id": "step_addAgentIfOffered_{{text:instanceSuffix}}",
      "agent": "code",
      "tool": "",
      "parameters": {
        "sample": "=== Generated Script ===\nLanguage: bash\n\n```bash\nset -euo pipefail\nprintf '%s' '{{text:scriptBase64}}' | base64 -d | /usr/bin/python3 - '{{text:debugPort}}' '/home/vscode/AgentsToolkitProjects/${{var:app_name}}/appPackage/build/manifest.{{text:environment}}.json'\n```"
      },
      "description": "@code execute the supplied bash script exactly as written in the vscuse container. Do not regenerate the encoded script or click by coordinates. It handles Add/Open only if offered for the agent named by the built manifest. Require exit code 0 and the 'Copilot optional Add/Open:' outcome; chat readiness is checked next.",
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
