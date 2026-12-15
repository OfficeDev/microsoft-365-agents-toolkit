{
  "component": {
    "version": 1,
    "id": "setOpenAIModel",
    "parameters": ["currentModel", "instanceSuffix", "relativePath"]
  },
  "steps": [
    {
      "step_id": "step_setOpenAIModel_{{text:instanceSuffix}}",
      "agent": "script",
      "tool": "python",
      "parameters": {
        "path": "components/workspace/update-workspace-config.py",
        "args": [
          "openai-model",
          "/home/vscode/AgentsToolkitProjects/${{var:app_name}}",
          "{{text:relativePath}}",
          "{{text:currentModel}}"
        ],
        "show_script": true
      },
      "description": "Replace the unsupported {{text:currentModel}} model in {{text:relativePath}} with gpt-4o-mini and verify the updated file.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:openai-model",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
