import json
import sys
import time
from pathlib import Path
from urllib.parse import urlsplit
from urllib.request import urlopen

from websockets.sync.client import connect


COPILOT_HOSTS = {"copilot.cloud.microsoft", "m365.cloud.microsoft"}

CHECK = r"""((agentName, clicked) => {
  if (document.visibilityState !== 'visible' || !document.body) return 'waiting';
  const visible = el => el.checkVisibility({opacityProperty: true, visibilityProperty: true});
  const all = (root, selector) => [...root.querySelectorAll(selector)].filter(visible);
  if (/\bchat\s+(?:isn['’]t|is not)\s+available\b/i.test(document.body.innerText)) return 'unavailable';
  if (all(document, '[role="alertdialog"]').length) return 'waiting';
  const dialogs = all(document, 'dialog,[role="dialog"]');
  const roots = dialogs.length ? dialogs : all(document, 'main,[role="main"]');
  if (roots.length !== 1) return 'waiting';
  const root = roots[0];
  const label = el => (el.getAttribute('aria-label') || '').trim();
  const title = el => {
    const ids = (el.getAttribute('aria-labelledby') || '').trim().split(/\s+/);
    return ids.map(id => document.getElementById(id)?.textContent.trim()).filter(Boolean).join(' ');
  };
  const headings = 'h1,h2,h3,h4,h5,h6,[role="heading"]';
  const scopes = 'dialog,[role="dialog"],[role="alertdialog"],main,[role="main"],article,[role="article"],section,[role="region"]';
  const identity = scope => {
    const names = [label(scope), title(scope)].filter(Boolean);
    const titles = all(scope, headings).filter(h => h.closest(scopes) === scope);
    if (titles.length) {
      const level = h => Number(h.getAttribute('aria-level') || h.tagName.slice(1)) || 2;
      const firstLevel = Math.min(...titles.map(level));
      const primary = titles.filter(h => level(h) === firstLevel);
      if (primary.length !== 1) return false;
      names.push(primary[0].innerText?.trim());
    }
    return names.length ? names.every(value => value === agentName) : undefined;
  };
  if (!dialogs.length) {
    const fields = all(root, 'textarea,[contenteditable="true"],[role="textbox"]');
    const editors = fields.map(el => ({
      el, names: [label(el), title(el), el.getAttribute('placeholder'), el.getAttribute('aria-placeholder')].filter(Boolean)
    }));
    if (editors.some(({names}) => names.includes('Message ' + agentName) ||
        (names.includes('Message Copilot') && identity(root) === true))) return 'chat';
    // Unknown editors might be a composer; only known search fields can coexist with a card.
    if (editors.some(({el, names}) => !el.closest('search,[role="search"],[role="searchbox"]') &&
        !names.some(value => /^search\b/i.test(value)))) return 'waiting';
  }
  const candidates = all(root, 'button,[role="button"]').filter(button => {
    if (!(button instanceof HTMLElement)) return false;
    const action = button.innerText.trim();
    if (!['Add', 'Open'].includes(action) || clicked.includes(action.toLowerCase()) ||
        button.closest(':disabled,[aria-disabled="true"],[inert]')) return false;
    const scope = button.closest(scopes);
    if (!scope || !root.contains(scope)) return false;
    const owner = identity(scope);
    const accessible = title(button) || label(button);
    if ([title(scope), label(scope)].some(value => value && value !== agentName)) return false;
    if (accessible === action + ' ' + agentName && owner === false) return false;
    if (accessible !== action + ' ' + agentName) {
      if (accessible && accessible !== action) return false;
      const parent = button.parentElement;
      if (!(parent === scope && owner === true && [title(scope), label(scope)].includes(agentName))) {
        const names = all(scope, '*').filter(el =>
          el instanceof HTMLElement && el.closest(scopes) === scope &&
          !el.closest('button,[role="button"]') && el.innerText.trim() === agentName &&
          ![...el.children].some(child => child.innerText?.trim() === agentName));
        if (names.length !== 1) return false;
        // A shared header can wrap the name and action separately; a page title cannot own another card.
        let header = parent;
        while (header !== scope && !header.contains(names[0])) header = header.parentElement;
        if (header === scope && (parent !== scope || owner !== true)) return false;
        // Details-section headings are not agent titles; a foreign page title still is.
        if (all(scope, 'h1,[role="heading"][aria-level="1"]').some(h =>
          h.closest(scopes) === scope && !header.contains(h))) return false;
        if (all(header, headings).some(h =>
          h.closest(scopes) === scope && h.innerText?.trim() !== agentName)) return false;
      }
    }
    const rect = button.getBoundingClientRect();
    return button.contains(document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2));
  });
  if (candidates.length !== 1) return 'waiting';
  const [button] = candidates;
  const action = button.innerText.trim().toLowerCase();
  button.click();
  return action;
})"""


def try_add_or_open(port, agent_name):
    if port not in (9223, 9225):
        raise ValueError("Unsupported Copilot Chrome debug port")
    clicked = []
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        with urlopen(f"http://127.0.0.1:{port}/json/list", timeout=3) as response:
            pages = [
                page for page in json.load(response)
                if page["type"] == "page" and urlsplit(page["url"]).scheme == "https"
                and urlsplit(page["url"]).hostname in COPILOT_HOSTS
            ]
        if len(pages) == 1:
            page = pages[0]
            with connect(f"ws://127.0.0.1:{port}/devtools/page/{page['id']}", open_timeout=3) as ws:
                expression = (
                    "['https://copilot.cloud.microsoft','https://m365.cloud.microsoft'].includes(location.origin)"
                    f" ? {CHECK}({json.dumps(agent_name)}, {json.dumps(clicked)}) : 'waiting'"
                )
                ws.send(json.dumps({"id": 1, "method": "Runtime.evaluate",
                                    "params": {"expression": expression, "returnByValue": True}}))
                reply = json.loads(ws.recv(timeout=3))
                if "error" in reply:
                    raise RuntimeError(
                        f"Could not inspect the Copilot preview: Runtime.evaluate CDP error {reply['error']['code']:d}"
                    )
                if "exceptionDetails" in reply["result"]:
                    details = reply["result"]["exceptionDetails"]
                    # Exception descriptions, stacks and URLs may contain page or account data.
                    kind = details.get("exception", {}).get("className")
                    if kind not in ("Error", "TypeError", "ReferenceError", "SyntaxError", "RangeError", "EvalError", "DOMException"):
                        kind = "JavaScript exception"
                    raise RuntimeError(
                        f"Could not inspect the Copilot preview: Runtime.evaluate raised {kind} "
                        f"at line {details['lineNumber'] + 1}, column {details['columnNumber'] + 1}"
                    )
                outcome = reply["result"]["result"]["value"]
                if outcome in ("add", "open"):
                    clicked.append(outcome)
                    if outcome == "open":
                        break
                    # The target can offer Open only after the installation completes.
                    deadline = time.monotonic() + 15
                elif outcome in ("chat", "unavailable"):
                    return " -> ".join([*clicked, outcome])
        time.sleep(0.5)
    return " -> ".join(clicked) if clicked else "not offered"


if __name__ == "__main__":
    manifest = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8-sig"))
    name = manifest["name"]["short"]
    if not isinstance(name, str) or not name.strip() or "{{" in name:
        raise ValueError("Expected a resolved app manifest short name")
    print("Copilot optional Add/Open:", try_add_or_open(int(sys.argv[1]), name.strip()))
