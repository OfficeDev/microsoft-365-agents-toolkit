import json
import sys
from pathlib import Path


launch_path, environment = sys.argv[1:]
profile, hint, port = {
    "local": ("Launch App in Teams (Chrome)", "${local:agent-hint}", "9223"),
    "dev": ("Preview in Copilot (Chrome)", "${agent-hint}", "9225"),
}[environment]
path = Path(launch_path)
original = path.read_bytes()
launch = json.loads(original)
configs = launch["configurations"]
matches = [
    c for c in configs
    if c["name"] == profile and c["type"] == "chrome" and c["request"] == "launch"
]
if len(matches) != 1:
    sys.exit(f"Expected exactly one Chrome launch configuration named {profile}")
chrome = matches[0]
old_url = "https://www.office.com/chat?auth=2"
preview_url = f"https://m365.cloud.microsoft/chat/entity1-d870f6cd-4aa5-4d42-9626-ab690c041429/{hint}?auth=2&developerMode=Basic"
if chrome.get("url") not in (old_url, preview_url):
    sys.exit(f"Unexpected preview URL for {profile}")
# The downloaded sample doesn't pin a Chrome debug port like the toolkit templates.
args = chrome.setdefault("runtimeArgs", [])
for flag in (f"--remote-debugging-port={port}", "--remote-debugging-address=127.0.0.1"):
    key = flag.split("=")[0]
    if any(arg.split("=")[0] == key and arg != flag for arg in args):
        sys.exit(f"Conflicting {key} for {profile}")
    if flag not in args:
        args.append(flag)
if environment == "local" and chrome["url"] == old_url:
    path.with_suffix(".json.bak").write_bytes(original)
for config in configs:
    if config.get("url") == old_url:
        config["url"] = preview_url
path.write_text(json.dumps(launch, ensure_ascii=False, indent=4) + "\n", encoding="utf-8")
