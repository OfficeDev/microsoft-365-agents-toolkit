{
  "component": {
    "version": 1,
    "id": "assertTeamsThreadReplied",
    "uiSurface": "browser",
    "hostSurface": "teams",
    "parameters": ["instanceSuffix", "message"],
    "recording": {
      "recordingId": "r_1214_061614",
      "stepId": "step_e1cc2e6e",
      "preconditions": [
        "dhash:787:644:16:5:112448ddb59d8d61",
        "dhash:787:644:96:5:2c24598686400501",
        "dhash:787:644:0:10:28bcb480a08081a1"
      ]
    }
  },
  "steps": [
    {
      "step_id": "step_teamsReply_assertLink_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion Microsoft Teams shows a clickable blue \"1 reply\" link in the lower right of the conversation, directly below the latest user message \"{{text:message}}\" and before \"Last reply\".",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:browser",
        "host_surface:teams",
        "action:assert-reply-link",
        "step_retry_timeout: 120"
      ]
    },
    {
      "step_id": "step_teamsReply_openThread_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "click",
      "parameters": { "button": "left", "x": 787, "y": 644 },
      "description": "Click the blue \"1 reply\" link under the latest message \"{{text:message}}\", immediately before \"Last reply\". Do not click \"View prompts\".",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_teamsReply_assertLink_{{text:instanceSuffix}}"],
      "preconditions": [
        "dhash:787:644:16:5:112448ddb59d8d61",
        "dhash:787:644:96:5:2c24598686400501"
      ],
      "postconditions": [],
      "tags": [
        "component:browser",
        "host_surface:teams",
        "action:open-reply-thread"
      ]
    },
    {
      "step_id": "step_assertChatReplied_assert_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the open Teams thread shows that the current assistant turn is complete and contains a non-empty response. The user's question, a reply count, and the reply composer are not assistant responses.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_teamsReply_openThread_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:browser",
        "action:assert-chat-response",
        "expectation:replied",
        "step_retry_timeout: 120"
      ]
    }
  ]
}
