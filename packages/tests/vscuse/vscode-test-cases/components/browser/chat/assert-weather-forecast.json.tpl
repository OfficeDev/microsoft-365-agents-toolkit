{
  "component": {
    "version": 1,
    "id": "assertWeatherForecast",
    "parameters": ["instanceSuffix", "message"]
  },
  "steps": [
    {
      "step_id": "step_assertWeatherForecast_{{text:instanceSuffix}}",
      "agent": "assertion",
      "tool": "",
      "parameters": {},
      "description": "@assertion the current completed assistant response to \"{{text:message}}\" provides actual weather forecast data for the requested place and day, including a concrete temperature with its unit. Text or an Adaptive Card is acceptable. A greeting, clarification asking which place or date, promise to fetch weather, or error is not forecast data. Do not require a tool name, trace panel, exact temperature, fixed card layout or JSON formatting.",
      "content_refs": [],
      "timeout": 30,
      "retry_count": 0,
      "continue_on_error": "false",
      "depends_on": [],
      "preconditions": [],
      "postconditions": [],
      "tags": [
        "component:browser",
        "action:assert-weather-forecast",
        "expectation:weather-forecast",
        "step_retry_timeout:120"
      ]
    }
  ]
}
