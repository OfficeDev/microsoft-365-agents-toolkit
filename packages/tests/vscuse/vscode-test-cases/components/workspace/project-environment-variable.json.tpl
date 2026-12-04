{
  "component": {
    "version": 1,
    "id": "setProjectEnvironmentVariable",
    "parameters": [
      "instanceSuffix",
      "mutationScriptBase64",
      "variableName",
      "variableValue"
    ],
    "recording": {
      "stepId": "step_setProjectEnvironmentVariable_assertUpdated_ccf982c7f_7_1",
      "screenshot": "screenshot_20261203_175428_160.jpg",
      "preconditions": [
        "dhash:1003:751:16:5:26e19da5ada4a4e0",
        "dhash:1003:751:96:5:20900c003dcccc5d"
      ]
    }
  },
  "steps": [
    {
      "step_id": "step_setProjectEnvironmentVariable_dismissNotifications_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "esc"
      },
      "description": "Press Escape to hide the Notification Center before opening the integrated terminal.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_openTerminal_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "keyboard_shortcut",
      "parameters": {
        "keys": "ctrl+shift+~"
      },
      "description": "Open a new integrated terminal in Visual Studio Code with Ctrl+Shift+~.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_dismissNotifications_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertTerminal_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion a new VS Code integrated terminal is visible and focused with a Bash shell prompt ready for input, and the Notification Center is not visible.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_openTerminal_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_typeCommand_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "type_text",
      "parameters": {
        "text": "read -rs VARIABLE_VALUE && PROJECT_DIR=\"/home/vscode/AgentsToolkitProjects/${{var:app_name}}\" VARIABLE_NAME=\"{{text:variableName}}\" VARIABLE_VALUE=\"$VARIABLE_VALUE\" python3 -c 'import base64;exec(base64.b64decode(\"{{text:mutationScriptBase64}}\"))' && printf '\\nVSCUSE_PROJECT_ENVIRONMENT_%s\\n' UPDATED"
      },
      "description": "Type the compiler-owned {{text:variableName}} mutation command for the dev project environment into the active integrated terminal.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertTerminal_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_runCommand_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "enter"
      },
      "description": "Press Enter to run the {{text:variableName}} mutation command and begin hidden value input.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_typeCommand_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_typeValue_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "type_text",
      "parameters": {
        "text": "{{text:variableValue}}"
      },
      "description": "Type the resolved {{text:variableName}} value into the Bash read command, which does not echo the value.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_runCommand_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_submitValue_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "enter"
      },
      "description": "Press Enter to submit the hidden {{text:variableName}} value and finish the verified mutation.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_typeValue_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_openNotificationsPalette_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "f1"
      },
      "description": "Press F1 to open the Command Palette after submitting the project environment value.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_submitValue_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertNotificationsPalette_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the Visual Studio Code Command Palette is visible with a > character in its input box and is ready to accept a command search.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_openNotificationsPalette_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_filterNotifications_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "type_text",
      "parameters": {
        "text": "Notifications: Show Notifications"
      },
      "description": "Type Notifications: Show Notifications into the active Command Palette.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertNotificationsPalette_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertNotificationsCommand_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the Command Palette input box reads >Notifications: Show Notifications and the highlighted command listed under it is titled Notifications: Show Notifications.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_filterNotifications_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_focusNotifications_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "enter"
      },
      "description": "Press Enter to show and focus Notification Center before dismissing it.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertNotificationsCommand_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertNotificationsVisible_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the Visual Studio Code Notification Center is visible above the status bar, ready to be hidden through the Command Palette.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_focusNotifications_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_openHideNotificationsPalette_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "f1"
      },
      "description": "Press F1 to open the Command Palette while Notification Center is visible.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertNotificationsVisible_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertHideNotificationsPalette_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the Visual Studio Code Command Palette is visible with a > character in its input box and is ready to accept a command search.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_openHideNotificationsPalette_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_filterHideNotifications_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "type_text",
      "parameters": {
        "text": "Notifications: Hide Notifications"
      },
      "description": "Type Notifications: Hide Notifications into the active Command Palette.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertHideNotificationsPalette_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertHideNotificationsCommand_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the Command Palette input box reads >Notifications: Hide Notifications and the highlighted command listed under it is titled Notifications: Hide Notifications.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_filterHideNotifications_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_hideNotifications_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "key_press",
      "parameters": {
        "key": "enter"
      },
      "description": "Press Enter to execute Notifications: Hide Notifications and uncover the terminal completion marker.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertHideNotificationsCommand_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertUpdated_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the VS Code integrated terminal visibly shows the exact text VSCUSE_PROJECT_ENVIRONMENT_UPDATED on a standalone line, followed by a Bash shell prompt, and the Notification Center is not visible.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_hideNotifications_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 120"
      ]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_closeTerminal_{{text:instanceSuffix}}",
      "agent": "interaction",
      "tool": "keyboard_shortcut",
      "parameters": {
        "keys": "ctrl+`"
      },
      "description": "Close the verified integrated terminal with Ctrl+`.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_assertUpdated_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": ["component:workspace", "operation:project-environment"]
    },
    {
      "step_id": "step_setProjectEnvironmentVariable_assertClosed_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the integrated terminal panel is no longer visible and the Visual Studio Code workbench is ready.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [
        "step_setProjectEnvironmentVariable_closeTerminal_{{text:instanceSuffix}}"
      ],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:workspace",
        "operation:project-environment",
        "step_retry_timeout: 30"
      ]
    }
  ]
}
