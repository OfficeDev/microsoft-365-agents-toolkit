{
  "component": {
    "version": 1,
    "uiSurface": "browser",
    "hostSurface": "teams",
    "id": "openFreshLocalApp",
    "parameters": ["instanceSuffix", "destination", "convergedSubject"]
  },
  "steps": [
    {
      "step_id": "step_openFreshLocalApp_details_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the foreground Teams app details card for ${{var:app_name}}local has an enabled primary Add button. A Store error, a different app or a card offering only Open is not this first-install state.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:browser", "host_surface:teams", "entry_state:app-details", "step_retry_timeout: 180"]
    },
    {
      "step_id": "step_openFreshLocalApp_add_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "click",
      "parameters": { "button": "left", "x": 265, "y": 214 },
      "description": "Click the \"Add\" button on the foreground Teams app details card for ${{var:app_name}}local.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_openFreshLocalApp_details_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:browser", "host_surface:teams", "entry_state:app-details", "ocr:true"]
    },
    {
      "step_id": "step_openFreshLocalApp_installed_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the foreground Teams installation confirmation for ${{var:app_name}}local says \"Added successfully!\" or \"Let's go\" and has an enabled Open button in that dialog. The original app details, Store results or an error do not count.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_openFreshLocalApp_add_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:browser", "host_surface:teams", "entry_state:added", "step_retry_timeout: 180"]
    },
    {
      "step_id": "step_openFreshLocalApp_open_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "click",
      "parameters": { "button": "left", "x": 533, "y": 508 },
      "description": "Click the recorded Open button in the current Teams installation confirmation.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_openFreshLocalApp_installed_{{text:instanceSuffix}}"],
      "preconditions": ["dhash:533:508:16:5:00987494ca4acacc", "dhash:533:508:96:5:000058a48598e36b"],
      "postconditions": [],
      "tags": ["component:browser", "host_surface:teams", "entry_state:added", "precondition_wait_timeout: 120"]
    },
    {
      "step_id": "step_openFreshLocalApp_assertReady_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion {{text:convergedSubject}}.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": ["step_openFreshLocalApp_open_{{text:instanceSuffix}}"],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:browser", "host_surface:teams", "readiness:{{text:destination}}-ready", "step_retry_timeout: 180"]
    }
  ]
}
