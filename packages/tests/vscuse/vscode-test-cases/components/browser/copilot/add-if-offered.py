import json
import re
import sys
import time
from pathlib import Path
from urllib.parse import parse_qs, urlsplit
from urllib.request import urlopen

COPILOT_HOSTS = {"copilot.cloud.microsoft", "m365.cloud.microsoft"}

CHECK = r"""((agentName, clicked, diagnose, previewUrl, sentMessage) => {
  const wait = reason => diagnose ? 'waiting:' + reason : 'waiting';
  if (document.visibilityState !== 'visible' || !document.body) return wait('no_body');
  const visible = el => {
    if (!el.checkVisibility({opacityProperty: true, visibilityProperty: true})) return false;
    const rect = el.getBoundingClientRect();
    if (rect.width <= 1 || rect.height <= 1) return false;
    const style = getComputedStyle(el);
    if (style.clip === 'rect(0px, 0px, 0px, 0px)' || style.clipPath === 'inset(50%)') return false;
    return true;
  };
  const all = (root, selector) => [...root.querySelectorAll(selector)].filter(visible);
  if (/\bchat\s+(?:isn['’]t|is not)\s+available\b/i.test(document.body.innerText)) return 'unavailable';
  if (all(document, '[role="alertdialog"]').length) return wait('alertdialog');
  const singleRoot = list => {
    if (!list.length) return null;
    return list.find(candidate => list.every(other => other === candidate || other.contains(candidate))) || null;
  };
  const dialogs = all(document, 'dialog,[role="dialog"]');
  const modals = dialogs.filter(el =>
    el.matches('dialog') || el.getAttribute('aria-modal') === 'true');
  const promotionButtons = modals.length === 1
    ? all(modals[0], 'button,[role="button"]').filter(el => el instanceof HTMLElement) : [];
  const mobilePromotion = modals.length === 1 && promotionButtons.length === 2 &&
    all(modals[0], 'h1,h2,h3,h4,h5,h6,[role="heading"],p,span,div').some(el =>
      (el.innerText || '').trim() === 'Get the Copilot mobile app') &&
    promotionButtons.some(el => el.innerText.trim() === 'Dismiss') &&
    promotionButtons.some(el => el.innerText.trim() === 'Email me') ? modals[0] : null;
  if (sentMessage != null && modals.length && !mobilePromotion) return wait('dialog');
  // Hover popovers can be nonmodal dialogs; only inspect the owned chat in this mode.
  const roots = dialogs.length && sentMessage == null ? dialogs : all(document, 'main,[role="main"]');
  const root = singleRoot(roots);
  if (!root) return wait(roots.length ? 'roots_multi' : 'roots_0');
  const label = el => (el.getAttribute('aria-label') || '').trim();
  const title = el => {
    const ids = (el.getAttribute('aria-labelledby') || '').trim().split(/\s+/);
    return ids.map(id => document.getElementById(id)?.textContent.trim()).filter(Boolean).join(' ');
  };
  const headings = 'h1,h2,h3,h4,h5,h6,[role="heading"]';
  const scopes = 'dialog,[role="dialog"],[role="alertdialog"],main,[role="main"],article,[role="article"]';
  const sectionHeadings = /^(?:about|actions|capabilities|description|details|developer|includes|instructions|knowledge|overview|permissions?\b|privacy|publisher|starter prompts|version|works in)/i;
  const headingText = h => h instanceof HTMLElement ? (h.innerText || '').trim() : '';
  const headingLevel = h => Number(h.getAttribute('aria-level') || h.tagName.slice(1)) || 2;
  const primaryHeading = (container, owningScope, allowSections, maxBottom = null) => {
    const titles = all(container, headings).filter(h =>
      h.closest(scopes) === owningScope &&
      (maxBottom === null || h.getBoundingClientRect().top < maxBottom));
    if (!titles.length) return undefined;
    const firstLevel = Math.min(...titles.map(headingLevel));
    let primary = titles.filter(h => headingLevel(h) === firstLevel);
    if (allowSections && primary.length > 1) {
      const nonSection = primary.filter(h => !sectionHeadings.test(headingText(h)));
      if (nonSection.length) primary = nonSection;
    }
    if (primary.length !== 1) return false;
    return headingText(primary[0]);
  };
  const exactTitles = (container, owningScope, maxTop) =>
    all(container, '*').filter(el =>
      el instanceof HTMLElement &&
      !el.closest('button,[role="button"],a,input,textarea') &&
      el.closest(scopes) === owningScope &&
      (el.innerText || '').trim() === agentName &&
      el.getBoundingClientRect().top < maxTop);
  const identity = scope => {
    const isMain = scope.matches('main,[role="main"]');
    const heading = primaryHeading(scope, scope, isMain);
    if (heading === false) return false;
    // A <main> landmark's aria-label commonly names the region ("Microsoft 365 Copilot"),
    // not an agent; when a primary visible heading exists inside <main>, use that heading.
    const names = isMain && heading !== undefined
      ? [heading]
      : [label(scope), title(scope), ...(heading !== undefined ? [heading] : [])].filter(Boolean);
    return names.length ? names.every(value => value === agentName) : undefined;
  };
  const hasNonButtonText = el => {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!node.nodeValue.trim()) continue;
      const parent = node.parentElement;
      if (!parent || !visible(parent)) continue;
      if (parent.closest('button,[role="button"]')) continue;
      return true;
    }
    return false;
  };
  const ownsPendingRoute = () => {
    if (sentMessage == null || !previewUrl) return false;
    const preview = new URL(previewUrl);
    if (preview.origin !== 'https://m365.cloud.microsoft' || preview.pathname !== '/chat/' ||
        preview.searchParams.get('source') !== 'agents-toolkit') return false;
    const expected = preview.searchParams.get('titleId');
    const route = /^\/chat\/agent\/(T_[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12})(?:[./]|$)/i.exec(location.pathname);
    const heading = primaryHeading(root, root, true);
    const generic = ['', 'Copilot', 'Microsoft 365 Copilot'];
    return expected && route && route[1].toLowerCase() === expected.toLowerCase() &&
      (heading === undefined || heading === 'Copilot') &&
      generic.includes(label(root)) && generic.includes(title(root));
  };
  const hasSentMessage = () => {
    const editable = 'textarea,[contenteditable="true"],[role="textbox"]';
    return sentMessage != null && all(root, 'p,span,div').some(el =>
      !el.closest(editable) && !el.querySelector(editable) &&
      (el.innerText || '').trim() === sentMessage.trim());
  };
  if (sentMessage != null && mobilePromotion) {
    if (clicked.includes('mobile_promotion') ||
        !(identity(root) === true || ownsPendingRoute()) || !hasSentMessage()) return wait('dialog');
    const dismiss = promotionButtons.find(el => el.innerText.trim() === 'Dismiss');
    if (dismiss.closest(':disabled,[aria-disabled="true"],[inert]')) return wait('dialog');
    const rect = dismiss.getBoundingClientRect();
    if (!dismiss.contains(document.elementFromPoint(
        rect.x + rect.width / 2, rect.y + rect.height / 2))) return wait('dialog');
    dismiss.click();
    return 'mobile_promotion_dismissed';
  }
  if (!dialogs.length || sentMessage != null) {
    const fields = all(root, 'textarea,[contenteditable="true"],[role="textbox"]');
    const editors = fields.map(el => ({
      el, names: [label(el), title(el), el.getAttribute('placeholder'), el.getAttribute('aria-placeholder')].filter(Boolean)
    }));
    const editor = editors.find(({names}) => names.includes('Message ' + agentName) ||
        (names.includes('Message Copilot') && (identity(root) === true || ownsPendingRoute())));
    if (editor) {
      if (sentMessage == null) return 'chat';
      if (!hasSentMessage()) return wait('message_pending');
      const rect = editor.el.getBoundingClientRect();
      const left = Math.max(0, rect.left), right = Math.min(innerWidth, rect.right);
      const top = Math.max(0, rect.top), bottom = Math.min(innerHeight, rect.bottom);
      if (right <= left || bottom <= top) return wait('composer_outside_viewport');
      return {x: (left + right) / 2, y: (top + bottom) / 2};
    }
    if (sentMessage != null) return wait('chat_not_ready');
    // Sign-in can lose the preview target and open the empty Chat/Cowork home instead.
    if (!clicked.length && location.pathname === '/home' && !location.search && !location.hash &&
        fields.length === 1 && fields[0].isContentEditable && !fields[0].innerText.trim() &&
        !root.innerText.includes(agentName)) {
      const modes = all(root, '[role="radio"]').map(el => el.innerText.trim());
      if (modes.includes('Chat') && modes.includes('Cowork')) {
        if (!previewUrl) return 'home';
        location.assign(previewUrl);
        return 'reopen';
      }
    }
    // Unknown editors might be a composer; only known search fields can coexist with a card.
    if (editors.some(({el, names}) => !el.closest('search,[role="search"],[role="searchbox"]') &&
        !names.some(value => /^search\b/i.test(value)))) return wait('unknown_editor');
  }
  const rejected = new Set();
  const diag = [];
  const candidates = all(root, 'button,[role="button"]').filter(button => {
    if (!(button instanceof HTMLElement)) return false;
    const action = button.innerText.trim();
    if (!['Add', 'Open'].includes(action) || clicked.includes(action.toLowerCase()) ||
        button.closest(':disabled,[aria-disabled="true"],[inert]')) return false;
    const scope = button.closest(scopes);
    if (!scope || !root.contains(scope)) { rejected.add('no_scope'); return false; }
    const rect = button.getBoundingClientRect();
    const maxBottom = rect.bottom;
    const heroHeading = primaryHeading(scope, scope, true, maxBottom);
    const exactAbove = exactTitles(scope, scope, maxBottom);
    let owner;
    if (heroHeading === false) owner = false;
    else if (heroHeading !== undefined) owner = heroHeading === agentName;
    else if (exactAbove.length) owner = true;
    else {
      const scopeLabels = [title(scope), label(scope)].filter(Boolean);
      owner = scopeLabels.length ? scopeLabels.every(value => value === agentName) : undefined;
    }
    const accessible = title(button) || label(button);
    if (owner === false) {
      rejected.add('owner_false');
      const role = (scope.getAttribute('role') || scope.tagName).toLowerCase().replace(/[^a-z0-9]/g, '');
      const hCount = all(scope, headings).filter(h => h.closest(scopes) === scope && h.getBoundingClientRect().top < maxBottom).length;
      diag.push('dlg' + (dialogs.length ? 1 : 0) + '_sc' + role + '_h' + hCount + '_e' + exactAbove.length);
      return false;
    }
    if (accessible !== action + ' ' + agentName) {
      if (owner !== true || (accessible && accessible !== action)) {
        rejected.add(owner !== true ? 'owner_unconfirmed' : 'label_mismatch');
        return false;
      }
      // Walk out of pure button/action-bar wrappers without crossing an unrelated card or heading.
      let container = button.parentElement;
      while (container && container !== scope &&
          !all(container, headings).some(h => h.closest(scopes) === scope) &&
          !hasNonButtonText(container)) {
        container = container.parentElement;
      }
      if (!container) { rejected.add('wrapper_mismatch'); return false; }
      if (container !== scope) {
        const containerHeading = primaryHeading(container, scope, true, maxBottom);
        if (containerHeading === false) { rejected.add('wrapper_mismatch'); return false; }
        if (containerHeading !== undefined) {
          if (containerHeading !== agentName) { rejected.add('wrapper_mismatch'); return false; }
        } else if (!exactTitles(container, scope, maxBottom).length) {
          rejected.add('wrapper_mismatch');
          return false;
        }
      }
    }
    if (!button.contains(document.elementFromPoint(rect.x + rect.width / 2, rect.y + rect.height / 2))) {
      rejected.add('obscured');
      return false;
    }
    return true;
  });
  if (candidates.length !== 1) {
    if (candidates.length > 1) return wait('candidates_multi');
    const suffix = diag.length ? '_' + diag[0] : '';
    return wait(rejected.size ? 'rejected_' + [...rejected].sort().join('_') + suffix : 'no_candidates');
  }
  const [button] = candidates;
  const action = button.innerText.trim().toLowerCase();
  button.click();
  return action;
})"""


def verified_preview_url(manifest_path, logs):
    environment = re.fullmatch(r"manifest\.(local|dev)\.json", manifest_path.name)
    if not environment:
        return None
    env_file = manifest_path.parents[2] / "env" / f".env.{environment[1]}"
    titles = re.findall(r"^M365_TITLE_ID=(.*)$", env_file.read_text(encoding="utf-8-sig"), re.M)
    if len(titles) != 1 or not re.fullmatch(r"T_[\da-fA-F]{8}(?:-[\da-fA-F]{4}){3}-[\da-fA-F]{12}", titles[0]):
        return None
    url = f"https://m365.cloud.microsoft/chat/?titleId={titles[0]}&source=agents-toolkit"
    for log in logs:
        with log.open(encoding="utf-8-sig") as lines:
            for line in lines:
                marker = "web client is being launched for you to debug the app: "
                if marker not in line or not line.rstrip().endswith("."):
                    continue
                candidate = line.rstrip().rsplit(marker, 1)[1][:-1]
                if candidate == url:
                    return url
                parsed = urlsplit(candidate)
                legacy = re.fullmatch(
                    r"/chat/entity1-[\da-fA-F]{8}(?:-[\da-fA-F]{4}){3}-[\da-fA-F]{12}/"
                    + re.escape(titles[0]),
                    parsed.path,
                )
                query = parse_qs(parsed.query, keep_blank_values=True)
                if (
                    parsed.scheme == "https" and parsed.netloc == "m365.cloud.microsoft"
                    and not parsed.fragment and legacy
                    and query.get("auth") == ["2"] and query.get("developerMode") == ["Basic"]
                    and set(query).issubset({"auth", "developerMode", "login_hint"})
                    and all(len(value) == 1 for value in query.values())
                ):
                    return url
    return None


def try_add_or_open(port, agent_name, manifest_path, sent_message=None):
    from websockets.sync.client import connect

    if port not in (9223, 9225):
        raise ValueError("Unsupported Copilot Chrome debug port")
    if sent_message is not None and not sent_message.strip():
        raise ValueError("Expected the sent Copilot message")
    clicked = []
    last_state = "pages_0"
    preview_url = None
    if sent_message is not None:
        logs = Path("/tmp").glob(
            "vscode-userdata-*/logs/*/window*/exthost/output_logging*/*Microsoft 365 Agents Toolkit.log"
        )
        preview_url = verified_preview_url(manifest_path, logs)
    started = time.monotonic()
    deadline = started + 20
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
                    f" ? {CHECK}({json.dumps(agent_name)}, {json.dumps(clicked)}, true, {json.dumps(preview_url)}, {json.dumps(sent_message)})"
                    " : 'waiting:origin_mismatch'"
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
                if sent_message is not None:
                    if outcome == "mobile_promotion_dismissed":
                        clicked.append("mobile_promotion")
                    if (isinstance(outcome, dict) and set(outcome) == {"x", "y"}
                            and all(isinstance(value, (int, float)) for value in outcome.values())):
                        ws.send(json.dumps({"id": 2, "method": "Input.dispatchMouseEvent",
                                            "params": {"type": "mouseMoved", **outcome}}))
                        moved = json.loads(ws.recv(timeout=3))
                        if "error" in moved:
                            raise RuntimeError("Could not move the pointer to the owned Copilot composer")
                        return "owned chat hover cleared"
                    last_state = outcome if isinstance(outcome, str) else "invalid_composer"
                elif outcome == "home" and time.monotonic() - started >= 5:
                    logs = Path("/tmp").glob(
                        "vscode-userdata-*/logs/*/window*/exthost/output_logging*/*Microsoft 365 Agents Toolkit.log"
                    )
                    preview_url = verified_preview_url(manifest_path, logs)
                    if not preview_url:
                        raise RuntimeError("Copilot home: no matching Toolkit preview launch for this project")
                elif outcome in ("add", "open", "reopen"):
                    clicked.append(outcome)
                    if outcome == "open" and "reopen" not in clicked:
                        break
                    deadline = min(started + 35, time.monotonic() + 15)
                elif outcome in ("chat", "unavailable"):
                    if outcome == "unavailable" and "reopen" in clicked:
                        raise RuntimeError("Copilot chat unavailable after reopening the Toolkit preview")
                    return " -> ".join([*clicked, outcome])
                elif isinstance(outcome, str) and outcome.startswith("waiting:"):
                    last_state = outcome
        else:
            last_state = f"pages_{len(pages)}"
        time.sleep(0.5)
    if sent_message is not None:
        raise RuntimeError(f"Could not verify the sent turn and owned Copilot composer ({last_state})")
    if "reopen" in clicked:
        raise RuntimeError(f"Copilot did not reach the expected agent after reopening the Toolkit preview ({last_state})")
    return " -> ".join(clicked) if clicked else f"not offered ({last_state})"


if __name__ == "__main__":
    if len(sys.argv) not in (3, 5) or (len(sys.argv) == 5 and sys.argv[3] != "clear-chat-hover"):
        raise ValueError("Expected a debug port, app manifest and optional clear-chat-hover message")
    manifest_path = Path(sys.argv[2])
    manifest = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    name = manifest["name"]["short"]
    if not isinstance(name, str) or not name.strip() or "{{" in name:
        raise ValueError("Expected a resolved app manifest short name")
    message = sys.argv[4] if len(sys.argv) == 5 else None
    label = "Copilot current-turn hover:" if message is not None else "Copilot optional Add/Open:"
    print(label, try_add_or_open(int(sys.argv[1]), name.strip(), manifest_path, message))
