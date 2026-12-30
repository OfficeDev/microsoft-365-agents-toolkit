const assert = require("node:assert/strict");
const { spawnSync } = require("node:child_process");
const { existsSync, readFileSync } = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const { chromium } = require("playwright");

const helper = path.join(
  __dirname,
  "../components/authentication/m365/ensure-password-signin.py",
);

test("VCB-257: password submission and method selection remain account/client scoped", async (t) => {
  const executablePath = [
    chromium.executablePath(),
    process.env.CHROME_BIN,
    process.env.ProgramFiles &&
      path.join(
        process.env.ProgramFiles,
        "Google",
        "Chrome",
        "Application",
        "chrome.exe",
      ),
    "/usr/bin/google-chrome",
    "/usr/bin/chromium",
  ].find((file) => file && existsSync(file));
  if (!executablePath)
    return t.skip("No local Chromium for the browser fixture");
  const browser = await chromium.launch({ executablePath });
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.route("**/*", (route) =>
    route.fulfill({ contentType: "text/html", body: "<main></main>" }),
  );
  const check = readFileSync(helper, "utf8").match(
    /^CHECK = r"""([\s\S]*?)"""$/m,
  )[1];
  const client = "7ea7c24c-b1f6-4a20-9d11-9ae12e9e7ac0";
  const account = "fixture@example.com";
  const inspect = (action, expected = account) =>
    page.evaluate(
      `(${check})(${JSON.stringify(expected)}, ${JSON.stringify(action)})`,
    );
  const fixture = async (markup) => {
    await page.setContent(markup);
    await page.evaluate(() => {
      window.clicks = [];
      document.addEventListener("click", (event) =>
        window.clicks.push(event.target.id),
      );
    });
  };
  const clicks = () => page.evaluate(() => window.clicks);
  await page.goto(
    `https://login.microsoftonline.com/common/oauth2/v2.0/authorize?client_id=${client}`,
  );
  await fixture(`<main><input type="email" value="${account}">
    <button id="next">Next</button></main>`);
  assert.equal(await inspect("ready"), "ready");
  assert.equal(await inspect("submit"), "submitted");
  assert.deepEqual(await clicks(), ["next"]);
  for (const style of ["opacity:0", "position:fixed;left:2000px"]) {
    await fixture(`<main><input type="email" value="${account}">
      <button>Next</button><div style="${style}"><input type="password"></div></main>`);
    assert.equal(await inspect("inspect"), "waiting");
  }
  await fixture(`<main><p>${account}</p><input type="password"></main>`);
  assert.equal(await inspect("inspect"), "password-ready");
  assert.equal(await inspect("focus"), "password-ready");
  assert.equal(await page.locator('input[type="password"]').inputValue(), "");
  await fixture(`<main><h1>Choose a way to sign in</h1>
    <button id="key">Face, fingerprint, PIN or security key</button>
    <button id="password">Use my password</button></main>`);
  assert.equal(await inspect("inspect"), "chooser");
  assert.equal(await inspect("choose"), "password-selected");
  assert.deepEqual(await clicks(), ["password"]);
  await fixture(`<main><h1>Choose a way to sign in</h1>
    <button id="password" disabled>Use my password</button></main>`);
  assert.equal(await inspect("choose"), "waiting");
  await page.locator("#password").evaluate((element) => {
    element.disabled = false;
  });
  assert.equal(await inspect("choose"), "password-selected");
  await fixture(`<main><h1>Choose a way to sign in</h1>
    <button>Use my password</button><button>Use my password</button></main>`);
  assert.equal(await inspect("choose"), "ambiguous-password-option");
  assert.deepEqual(await clicks(), []);
  await fixture(
    `<main><h1>Complete MFA</h1><button id="password">Use my password</button></main>`,
  );
  assert.equal(await inspect("inspect"), "waiting");
  assert.equal(await inspect("choose"), "password-not-offered");
  assert.deepEqual(await clicks(), []);
  await fixture(
    `<main><input type="email" value="another@example.com"><button id="next">Next</button></main>`,
  );
  assert.equal(await inspect("submit"), "account-mismatch");
  assert.deepEqual(await clicks(), []);
  await page.goto(
    "https://login.microsoftonline.com/common/oauth2/v2.0/authorize?client_id=another",
  );
  await fixture(
    `<main><input type="email" value="${account}"><button id="next">Next</button></main>`,
  );
  assert.equal(await inspect("submit"), "wrong-client");
  assert.deepEqual(await clicks(), []);
  await page.goto("https://login.microsoft.com/common/bridge/fido");
  await fixture("<main>Face, fingerprint, PIN or security key</main>");
  assert.equal(await inspect("inspect"), "fido");
  await page.goto("https://example.com/common/bridge/fido");
  await fixture("<main>Face, fingerprint, PIN or security key</main>");
  assert.equal(await inspect("inspect"), "wrong-origin");
});

test("VCB-257: only a primary security-key request is cancelled and no credentials are typed", () => {
  const program = `
import importlib.util
spec = importlib.util.spec_from_file_location("password_signin", ${JSON.stringify(helper)})
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)
module.get_target = lambda expected: {"id": "owned"}
module.time.sleep = lambda seconds: None
for states, expected_cancel in [
    (["submitted", "password-ready", "password-ready"], 0),
    (["submitted", "fido", "chooser", "password-selected", "password-ready", "password-ready"], 1),
    (["submitted", "fido", "chooser", "waiting", "chooser", "password-selected", "password-ready", "password-ready"], 1),
]:
    actions = []
    results = iter(states)
    module.evaluate = lambda target, expected, action: (actions.append(action), next(results))[1]
    module.bring_to_front = lambda target: actions.append("front")
    module.cancel_key_request = lambda: actions.append("cancel")
    module.ensure_password_signin("fixture@example.com")
    assert actions.count("cancel") == expected_cancel, actions
    assert not any("type" in action for action in actions)
actions = []
results = iter(["submitted", "waiting"])
module.evaluate = lambda target, expected, action: (actions.append(action), next(results))[1]
module.cancel_key_request = lambda: actions.append("cancel")
try:
    module.ensure_password_signin("fixture@example.com", timeout=0)
except TimeoutError:
    assert "cancel" not in actions
else:
    raise AssertionError("An unknown/MFA challenge must not be bypassed")
`;
  const result = spawnSync(
    process.platform === "win32" ? "python" : "python3",
    ["-B", "-c", program],
    { encoding: "utf8", timeout: 20000 },
  );
  assert.equal(result.status, 0, `${result.stdout}\n${result.stderr}`);
});
