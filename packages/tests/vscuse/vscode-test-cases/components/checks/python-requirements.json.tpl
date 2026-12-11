{
  "component": {
    "version": 1,
    "id": "verifyPythonRequirements",
    "parameters": ["instanceSuffix", "requirementsPath"]
  },
  "steps": [
    {
      "step_id": "step_verifyPythonRequirements_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/checks/verify-python-requirements.py",
        "args": [
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:requirementsPath}}",
          "--wait-seconds",
          "300"
        ],
        "show_script": true
      },
      "description": "Verify the project's Python virtual environment satisfies {{text:requirementsPath}} and has no broken dependencies, without installing packages.",
      "content_refs": [],
      "timeout": 330,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:checks",
        "assertion:python-requirements",
        "step_retry_timeout:300"
      ]
    }
  ]
}
