# Copyright (c) Microsoft Corporation.
# Licensed under the MIT license.

import json
from pathlib import Path
import sys
import time
from urllib.parse import parse_qs, urlsplit
from urllib.request import Request, urlopen

CLIENT_ID = "7ea7c24c-b1f6-4a20-9d11-9ae12e9e7ac0"
PORT_FILE = Path("/tmp/chrome-user-data-vscode/DevToolsActivePort")

CHECK = r"""((expected, action) => {
  if (location.href === 'about:blank') return 'waiting';
  if (!['https://login.microsoftonline.com', 'https://login.microsoft.com'].includes(location.origin))
    return 'wrong-origin';
  if (document.visibilityState !== 'visible' || !document.body) return 'waiting';
  const visible = el => {
    if (!(el instanceof HTMLElement) ||
        !el.checkVisibility({opacityProperty: true, visibilityProperty: true})) return false;
    const rect = el.getBoundingClientRect();
    return rect.width > 1 && rect.height > 1 && rect.right > 0 && rect.bottom > 0 &&
      rect.left < innerWidth && rect.top < innerHeight;
  };
  const all = selector => [...document.querySelectorAll(selector)].filter(visible);
  const text = el => (el.innerText || el.value || el.getAttribute('aria-label') || '').trim();
  const actionable = el => {
    if (el.closest(':disabled,[aria-disabled="true"],[inert]')) return false;
    const rect = el.getBoundingClientRect();
    return el.contains(document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2));
  };
  const password = all('input[type="password"]')[0];
  if (action === 'ready' || action === 'submit') {
    if (new URL(location.href).searchParams.get('client_id') !== '7ea7c24c-b1f6-4a20-9d11-9ae12e9e7ac0')
      return 'wrong-client';
    const account = all('input:not([type="password"])').some(el =>
      String(el.value || '').trim().toLowerCase() === expected.toLowerCase());
    if (!account) return 'account-mismatch';
    const next = all('button,input[type="submit"],[role="button"]').filter(el =>
      text(el) === 'Next' && actionable(el));
    if (next.length !== 1) return 'waiting';
    if (action === 'ready') return 'ready';
    next[0].click();
    return 'submitted';
  }
  if (password) {
    if (!(document.body.innerText.toLowerCase().includes(expected.toLowerCase()) ||
        (password.getAttribute('aria-label') || '').toLowerCase().includes(expected.toLowerCase())))
      return 'account-mismatch';
    if (action === 'focus') password.focus();
    return 'password-ready';
  }
  const chooser = all('h1,h2,[role="heading"]').some(el => text(el) === 'Choose a way to sign in');
  if (chooser) {
    if (action !== 'choose') return 'chooser';
    const options = all('button,a,[role="button"],[tabindex]').filter(el =>
      text(el) === 'Use my password' && actionable(el));
    if (!options.length) return 'waiting';
    if (options.length !== 1) return 'ambiguous-password-option';
    options[0].click();
    return 'password-selected';
  }
  if (action === 'choose') return 'password-not-offered';
  if (location.pathname.includes('/bridge/fido') &&
      document.body.innerText.includes('Face, fingerprint, PIN or security key')) return 'fido';
  return 'waiting';
})"""


def command(target, method, params):
    from websockets.sync.client import connect

    with connect(target["webSocketDebuggerUrl"], open_timeout=3) as socket:
        socket.send(json.dumps({"id": 1, "method": method, "params": params}))
        reply = json.loads(socket.recv(timeout=3))
    if "error" in reply or "exceptionDetails" in reply.get("result", {}):
        raise RuntimeError("Could not inspect the Microsoft authentication tab")
    return reply["result"]


def evaluate(target, expected, action):
    result = command(
        target, "Runtime.evaluate",
        {"expression": f"({CHECK})({json.dumps(expected)}, {json.dumps(action)})", "returnByValue": True},
    )
    return result["result"]["value"]


def get_target(expected):
    port = int(PORT_FILE.read_text().splitlines()[0])
    if not 0 < port < 65536:
        raise ValueError("Invalid Chrome authentication debug port")
    with urlopen(f"http://127.0.0.1:{port}/json/list", timeout=3) as response:
        pages = json.load(response)
    candidates = []
    for page in pages:
        url = urlsplit(page.get("url", ""))
        socket = urlsplit(page.get("webSocketDebuggerUrl", ""))
        if (
            page.get("type") == "page" and url.scheme == "https"
            and url.hostname in ("login.microsoftonline.com", "login.microsoft.com")
            and parse_qs(url.query).get("client_id") == [CLIENT_ID]
            and socket.scheme == "ws" and socket.hostname in ("localhost", "127.0.0.1")
            and socket.port == port and socket.path.startswith("/devtools/page/")
            and evaluate(page, expected, "ready") == "ready"
        ):
            candidates.append(page)
    if len(candidates) != 1:
        raise RuntimeError("Expected one visible Toolkit sign-in form for the provided account")
    return candidates[0]


def bring_to_front(target):
    command(target, "Page.bringToFront", {})


def cancel_key_request():
    request = Request(
        "http://127.0.0.1:6081/api/v1/interaction/key_press",
        data=json.dumps({"key": "esc"}).encode(),
        headers={"Content-Type": "application/json"},
    )
    with urlopen(request, timeout=5) as response:
        result = json.load(response)
    if result.get("success") is not True:
        raise RuntimeError("Could not cancel the uncompleted primary security-key request")


def ensure_password_signin(expected, timeout=60):
    if not expected.strip():
        raise ValueError("Expected a Microsoft 365 account")
    target = get_target(expected)
    if evaluate(target, expected, "submit") != "submitted":
        raise RuntimeError("Could not submit the verified Microsoft 365 account")
    deadline = time.monotonic() + timeout
    cancelled = False
    while True:
        state = evaluate(target, expected, "inspect")
        if state == "password-ready":
            if evaluate(target, expected, "focus") != "password-ready":
                raise RuntimeError("Could not focus the verified account's password input")
            return
        if state == "wrong-origin":
            origin = command(
                target, "Runtime.evaluate",
                {"expression": "location.origin", "returnByValue": True},
            )["result"]["value"]
            raise RuntimeError(f"Unsupported Microsoft authentication origin ({origin})")
        if state == "account-mismatch":
            raise RuntimeError(f"Microsoft authentication changed origin or account ({state})")
        if state == "chooser":
            choice = evaluate(target, expected, "choose")
            if choice not in ("password-selected", "password-ready", "waiting", "password-not-offered"):
                raise RuntimeError("Microsoft did not offer an unambiguous password sign-in method")
        elif state == "fido" and not cancelled:
            bring_to_front(target)
            cancel_key_request()
            cancelled = True
        if time.monotonic() >= deadline:
            raise TimeoutError("Password sign-in was not offered; required or unknown challenges were not bypassed")
        time.sleep(0.25)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: ensure-password-signin.py <account_name>")
    ensure_password_signin(sys.argv[1])
    print("Verified Microsoft password sign-in is ready; no credentials were entered")
