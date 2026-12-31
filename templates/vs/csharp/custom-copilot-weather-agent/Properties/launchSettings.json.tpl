{
  "profiles": {
    "Microsoft 365 Agents Playground": {
      "commandName": "Project",
      "dotnetRunMessages": true,
      "applicationUrl": "http://localhost:5130",
      "environmentVariables": {
        "ASPNETCORE_ENVIRONMENT": "Playground",
        "AGENTSSDK_ALLOW_ANONYMOUS": "true",
        "TEAMSFX_NOTIFICATION_STORE_FILENAME": ".notification.playgroundstore.json",
        "UPDATE_TEAMS_APP": "false"
      },
      "hotReloadProfile": "aspnetcore"
    },
    "Start Project": {
      "commandName": "Project",
      "dotnetRunMessages": true,
      "applicationUrl": "http://localhost:5130",
      "environmentVariables": {
        "ASPNETCORE_ENVIRONMENT": "Development"
      },
      "hotReloadProfile": "aspnetcore"
    },
  }
}