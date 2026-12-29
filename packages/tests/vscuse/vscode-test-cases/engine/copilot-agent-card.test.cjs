const assert = require("node:assert/strict");
const { execFileSync } = require("node:child_process");
const {
  existsSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const test = require("node:test");
const { chromium } = require("playwright");

test("VCB-223: recorded Copilot chat previews handle the card between sign-in and the first chat interaction", (t) => {
  const plans = path.join(__dirname, "../plans");
  const tmp = mkdtempSync(path.join(os.tmpdir(), "copilot-card-"));
  t.after(() => rmSync(tmp, { recursive: true, force: true }));
  for (const [file, signedIn, chat, project, env, port] of [
    [
      "Regular_DA_Add_Action_And_Capability_Remote_Debug",
      "step_d97366c3",
      "step_regularDaAssertAgentChat",
      "${{var:app_name}}",
      "dev",
      "9225",
    ],
    [
      "Sample_Da_Ristorante_Api_Local_Debug",
      "step_373fa827",
      "step_5aca54bb",
      "da-ristorante-api",
      "local",
      "9223",
    ],
    [
      "Sample_Da_Ristorante_Api_Remote_Debug",
      "step_e135b1dd",
      "step_14ed8d85",
      "da-ristorante-api",
      "dev",
      "9225",
    ],
  ]) {
    const plan = JSON.parse(
      readFileSync(path.join(plans, `${file}.json`), "utf8"),
    );
    const cards = plan.steps.filter((step) =>
      step.tags.includes("action:add-agent-if-offered"),
    );
    assert.equal(cards.length, 1, file);
    const [card] = cards;
    const order = plan.plan_metadata.execution_order;
    const start = order.indexOf(signedIn);
    assert.deepEqual(
      order.slice(start, start + 3),
      [signedIn, card.step_id, chat],
      file,
    );
    assert.equal(card.agent, "script");
    assert.equal(card.tool, "python");
    assert.deepEqual(card.parameters, {
      path: "components/browser/copilot/add-if-offered.py",
      args: [
        port,
        `/home/vscode/AgentsToolkitProjects/${project}/appPackage/build/manifest.${env}.json`,
      ],
      show_script: true,
    });
    if (project === "da-ristorante-api") {
      const prepare = plan.steps.find((s) =>
        s.parameters.path?.endsWith("/prepare-ristorante-launch.py"),
      );
      assert.equal(prepare.agent, "script");
      assert.equal(prepare.parameters.show_script, true);
      assert.ok(order.indexOf(prepare.step_id) < start);
      assert.deepEqual(prepare.parameters.args, [
        `/home/vscode/AgentsToolkitProjects/${project}/.vscode/launch.json`,
        env,
      ]);
      const launch = path.join(tmp, "launch.json");
      const configurations = [
        "Launch App in Teams (Chrome)",
        "Preview in Copilot (Chrome)",
      ].map((name) => ({
        name,
        type: "chrome",
        request: "launch",
        url: "https://www.office.com/chat?auth=2",
      }));
      writeFileSync(launch, JSON.stringify({ configurations }));
      execFileSync(process.platform === "win32" ? "python" : "python3", [
        path.join(plans, "..", prepare.parameters.path),
        launch,
        env,
      ]);
      const updated = JSON.parse(readFileSync(launch, "utf8")).configurations;
      const index = env === "local" ? 0 : 1;
      assert.ok(
        updated[index].url.includes(
          env === "local" ? "${local:agent-hint}" : "${agent-hint}",
        ),
      );
      assert.deepEqual(updated[index].runtimeArgs, [
        `--remote-debugging-port=${port}`,
        "--remote-debugging-address=127.0.0.1",
      ]);
      assert.equal(updated[1 - index].runtimeArgs, undefined);
    }
  }
});

test("VCB-241 / VCB-258: only the current environment's verified logged Toolkit launch can be reopened", (t) => {
  const root = mkdtempSync(path.join(os.tmpdir(), "copilot-preview-"));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const helper = path.join(
    __dirname,
    "../components/browser/copilot/add-if-offered.py",
  );
  execFileSync(process.platform === "win32" ? "python" : "python3", [
    "-c",
    `
import runpy, sys
from pathlib import Path
preview_url = runpy.run_path(sys.argv[1])["verified_preview_url"]
project = Path(sys.argv[2])
env = project / "env"
env.mkdir()
manifest = project / "appPackage" / "build" / "manifest.local.json"
title = "T_11111111-2222-3333-4444-555555555555"
url = f"https://m365.cloud.microsoft/chat/?titleId={title}&source=agents-toolkit"
log = project / "toolkit.log"
(env / ".env.dev").write_text(f"M365_TITLE_ID={title}\\n")
(env / ".env.local").write_text(f"M365_TITLE_ID={title[:-1]}6\\n")
log.write_text(f"Copilot web client is being launched for you to debug the app: {url}.\\n")
assert preview_url(manifest, [log]) is None
(env / ".env.local").write_text(f"M365_TITLE_ID={title}\\n")
assert preview_url(manifest, [log]) == url
assert preview_url(manifest, []) is None
log.write_text(f"Copilot web client is being launched for you to debug the app: {url}&extra=1.\\n")
assert preview_url(manifest, [log]) is None
legacy = f"https://m365.cloud.microsoft/chat/entity1-d870f6cd-4aa5-4d42-9626-ab690c041429/{title}?auth=2&login_hint=fixture%40example.com&developerMode=Basic"
log.write_text(f"Copilot web client is being launched for you to debug the app: {legacy}.\\n")
assert preview_url(manifest, [log]) == url
for invalid in [
    legacy.replace(title, title[:-1] + "6"),
    legacy.replace("m365.cloud.microsoft", "example.com"),
    legacy + "&unexpected=1",
]:
    log.write_text(f"Copilot web client is being launched for you to debug the app: {invalid}.\\n")
    assert preview_url(manifest, [log]) is None
`,
    helper,
    root,
  ]);
});

test("VCB-216: only activate an unambiguous card for the current agent", async (t) => {
  const executablePath = [
    chromium.executablePath(),
    process.env.CHROME_BIN,
    "/usr/bin/google-chrome",
    "/usr/bin/chromium",
    process.env.ProgramFiles &&
      path.join(
        process.env.ProgramFiles,
        "Google",
        "Chrome",
        "Application",
        "chrome.exe",
      ),
  ].find((file) => file && existsSync(file));
  if (!executablePath)
    return t.skip("No local Chromium for the browser fixture");
  const browser = await chromium.launch({ executablePath });
  t.after(() => browser.close());
  const page = await browser.newPage();
  // Serve fixtures locally in Playwright, including the origin gate used by the component.
  await page.route("**/*", (route) =>
    route.fulfill({ contentType: "text/html", body: "<main></main>" }),
  );
  await page.goto("https://copilot.cloud.microsoft/");
  const script = readFileSync(
    path.join(__dirname, "../components/browser/copilot/add-if-offered.py"),
    "utf8",
  );
  const check = script.match(/^CHECK = (?:r)?"""([\s\S]*?)"""$/m)[1];
  const name = "Fixture Agent dev";
  const inspect = (clicked = [], previewUrl = null) =>
    page.evaluate(
      `(${check})(${JSON.stringify(name)}, ${JSON.stringify(clicked)}, false, ${JSON.stringify(previewUrl)})`,
    );
  const fixture = async (markup) => {
    await page.setContent(markup);
    await page.evaluate(() => {
      window.clicks = [];
      document.addEventListener("click", (e) =>
        window.clicks.push(e.target.id),
      );
    });
  };
  const clicks = () => page.evaluate(() => window.clicks);
  const card = (body, title = name) =>
    `<div role="dialog"><h2>${title}</h2>${body}</div>`;
  const open = '<button id="open">Open</button>';
  await t.test(
    "VCB-256: only the owned sent turn may dismiss a mobile-app promotion",
    async () => {
      const title = "T_11111111-2222-3333-4444-555555555555";
      const message = "Briefly explain a Teams agent in one sentence.";
      const preview = `https://m365.cloud.microsoft/chat/?titleId=${title}&source=agents-toolkit`;
      const main = `<main aria-label="Microsoft 365 Copilot"><h1>Copilot</h1>
        <p>${message}</p><div role="textbox" aria-label="Message Copilot"
        contenteditable="true" style="width:300px;height:60px"></div></main>`;
      const promotion = `<div role="dialog" aria-modal="true">
        <h2>Get the Copilot mobile app</h2>
        <button id="dismiss" onclick="this.parentElement.remove()">Dismiss</button>
        <button id="email">Email me</button></div>`;
      const hover = (clicked = [], sent = message, verified = preview) =>
        page.evaluate(
          `(${check})(${JSON.stringify(name)}, ${JSON.stringify(clicked)}, false, ${JSON.stringify(verified)}, ${JSON.stringify(sent)})`,
        );
      await page.goto(
        `https://copilot.cloud.microsoft/chat/agent/${title}.agent-id`,
      );
      await fixture(main + promotion);
      assert.equal(await hover(), "mobile_promotion_dismissed");
      assert.deepEqual(await clicks(), ["dismiss"]);
      assert.equal(typeof (await hover(["mobile_promotion"])), "object");
      assert.deepEqual(await clicks(), ["dismiss"]);
      for (const [markup, clicked, sent, verified] of [
        [main + promotion, ["mobile_promotion"], message, preview],
        [main + promotion, [], "message not sent", preview],
        [main + promotion, [], message, null],
        [
          main + promotion.replace("Get the Copilot mobile app", "Sign in"),
          [],
          message,
          preview,
        ],
        [
          main +
            promotion.replace(
              '<button id="email">',
              '<button id="second-dismiss">Dismiss</button><button id="email">',
            ),
          [],
          message,
          preview,
        ],
      ]) {
        await fixture(markup);
        assert.equal(await hover(clicked, sent, verified), "waiting");
        assert.deepEqual(await clicks(), []);
      }
    },
  );
  await t.test(
    "VCB-247: an owned sent turn supplies a safe composer hover target without editing the chat",
    async () => {
      const message = "Briefly explain a Teams agent in one sentence.";
      const inspectHover = (sent = message) =>
        page.evaluate(
          `(${check})(${JSON.stringify(name)}, [], false, null, ${JSON.stringify(sent)})`,
        );
      await fixture(
        `<style>#hover-popup{display:none}#hover-trigger:hover + #hover-popup{display:block}</style>
       <button id="hover-trigger" style="position:fixed;top:0;left:0">Create page</button>
       <div id="hover-popup" role="dialog" aria-modal="false">Turn your content into a shareable page</div>
       <main><h1>${name}</h1><p>${message}</p><p>A Teams agent helps people inside Teams.</p>
       <div role="textbox" aria-label="Message Copilot" contenteditable="true"
            style="display:block;width:300px;height:60px">draft</div></main>`,
      );
      await page.locator("#hover-trigger").hover();
      assert.equal(await page.locator("#hover-popup").isVisible(), true);
      const point = await inspectHover();
      assert.equal(typeof point, "object");
      const bounds = await page.getByRole("textbox").boundingBox();
      assert.ok(point.x > bounds.x && point.x < bounds.x + bounds.width);
      assert.ok(point.y > bounds.y && point.y < bounds.y + bounds.height);
      await page.mouse.move(point.x, point.y);
      assert.equal(await page.locator("#hover-popup").isVisible(), false);
      assert.equal(await page.getByRole("textbox").innerText(), "draft");
      assert.deepEqual(await clicks(), []);
      assert.equal(await inspectHover("message not sent"), "waiting");
      await page.evaluate(() => {
        const dialog = document.createElement("div");
        dialog.setAttribute("role", "dialog");
        dialog.setAttribute("aria-modal", "true");
        dialog.textContent = "Sign in";
        document.body.append(dialog);
      });
      assert.equal(await inspectHover(), "waiting");
      await fixture(
        `<main><h1>${name}</h1><div role="textbox" aria-label="Message Copilot"
          contenteditable="true" style="height:40px">${message}</div></main>`,
      );
      assert.equal(await inspectHover(), "waiting");
      await fixture(
        "<main><h1>Another agent</h1><p>" +
          message +
          '</p><div role="textbox" aria-label="Message Copilot" contenteditable="true" style="height:40px"></div></main>',
      );
      assert.equal(await inspectHover(), "waiting");
      assert.deepEqual(await clicks(), []);
    },
  );
  await t.test(
    "VCB-247: an exact logged title route owns the generic pending Copilot composer",
    async () => {
      const title = "T_11111111-2222-3333-4444-555555555555";
      const message = "Briefly explain a Teams agent in one sentence.";
      const preview = `https://m365.cloud.microsoft/chat/?titleId=${title}&source=agents-toolkit`;
      const markup = `<main aria-label="Microsoft 365 Copilot"><h1>Copilot</h1>
        <p>${message}</p><p>Lining things up...</p>
        <div role="textbox" aria-label="Message Copilot" contenteditable="true"
          style="width:300px;height:60px"></div></main>`;
      const inspectHover = (verified = preview, sent = message) =>
        page.evaluate(
          `(${check})(${JSON.stringify(name)}, [], false, ${JSON.stringify(verified)}, ${JSON.stringify(sent)})`,
        );
      await page.goto(
        `https://copilot.cloud.microsoft/chat/agent/${title}.agent-id`,
      );
      await fixture(markup);
      assert.equal(typeof (await inspectHover()), "object");
      assert.deepEqual(await clicks(), []);
      assert.equal(await inspectHover(null), "waiting");
      assert.equal(await inspectHover(preview, "Not published"), "waiting");
      await fixture(
        markup.replace("<h1>Copilot</h1>", "<h1>Another agent</h1>"),
      );
      assert.equal(await inspectHover(), "waiting");
      await fixture(
        markup + '<div role="dialog" aria-modal="true">Sign in</div>',
      );
      assert.equal(await inspectHover(), "waiting");
      await page.goto(
        "https://copilot.cloud.microsoft/chat/agent/T_99999999-2222-3333-4444-555555555555.agent-id",
      );
      await fixture(markup);
      assert.equal(await inspectHover(), "waiting");
      await page.goto("https://copilot.cloud.microsoft/");
    },
  );
  await t.test(
    "VCB-241: only idle Copilot home is eligible to reopen a preview",
    async () => {
      const home = `<main><h1>Welcome</h1><span role="textbox" contenteditable="true" style="display:block;height:30px"></span>
      <button role="radio">Chat</button><button role="radio">Cowork</button></main>`;
      await page.goto("https://copilot.cloud.microsoft/home");
      await fixture(home);
      assert.equal(await inspect(), "home");
      assert.equal(await inspect(["add"]), "waiting");
      const preview =
        "https://m365.cloud.microsoft/chat/?titleId=fixture&source=agents-toolkit";
      assert.equal(await inspect(["reopen"], preview), "waiting");
      await fixture(home.replace("</span>", "draft</span>"));
      assert.equal(await inspect([], preview), "waiting");
      await fixture(home + card("<button>Dismiss</button>", "Mobile"));
      assert.equal(await inspect([], preview), "waiting");
      await fixture(home);
      const navigated = page.waitForURL(preview, { timeout: 5000 });
      assert.equal(await inspect([], preview), "reopen");
      await navigated;
      await page.goto(
        "https://copilot.cloud.microsoft/chat/conversation/other",
      );
      await fixture(home);
      assert.equal(await inspect([], preview), "waiting");
      assert.deepEqual(await clicks(), []);
      await page.goto("https://copilot.cloud.microsoft/");
    },
  );
  await t.test("wait for a document body after navigation", async () => {
    await fixture("<main></main>");
    await page.evaluate(() => document.body.remove());
    assert.equal(await inspect(), "waiting");
  });
  await t.test(
    "an SVG control cannot obscure the matching HTML action",
    async () => {
      await fixture(
        card(
          '<svg role="button" aria-label="Help" width="20" height="20"></svg>' +
            open,
        ),
      );
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);
    },
  );
  await fixture(
    `<div role="dialog"><button id="add" aria-label="Add ${name}">Add</button></div>`,
  );
  assert.equal(await inspect(), "add");
  assert.deepEqual(await clicks(), ["add"]);
  await fixture(card(`<button id="add" aria-label="Add ${name}">Add</button>`));
  assert.equal(await inspect(), "add");
  assert.equal(await inspect(["add"]), "waiting"); // The Add UI can linger after a click.
  await page.locator("#add").evaluate((el, markup) => {
    el.outerHTML = markup;
  }, open);
  assert.equal(await inspect(["add"]), "open");
  await inspect(["add", "open"]);
  assert.deepEqual(await clicks(), ["add", "open"]);

  await fixture(`<main><h1>${name}</h1>${open}</main>`);
  assert.equal(await inspect(), "open");
  await inspect(["open"]);
  assert.deepEqual(await clicks(), ["open"]);

  await fixture(
    `<main><h1>${name}</h1><textarea aria-label="Message ${name}"></textarea></main>`,
  );
  assert.equal(await inspect(), "chat");
  assert.deepEqual(await clicks(), []);

  await t.test(
    "VCB-216: a page title does not own a recommendation's Open",
    async () => {
      for (const otherTitle of ["<h2>Another agent</h2>", "Another agent"]) {
        await fixture(
          `<main><h1>${name}</h1><div>${otherTitle}${open}</div></main>`,
        );
        assert.equal(await inspect(), "waiting");
        assert.deepEqual(await clicks(), []);
      }
    },
  );

  await t.test("VCB-216: a search field is not the chat composer", async () => {
    const search = '<textarea aria-label="Search agents"></textarea>';
    const button = `<button id="open" aria-label="Open ${name}">Open</button>`;
    await fixture(`<main><h1>${name}</h1>${search}${button}</main>`);
    assert.equal(await inspect(), "open");
    assert.deepEqual(await clicks(), ["open"]);

    await fixture(
      `<main><h1>${name}</h1>${search}<textarea placeholder="Message Copilot"></textarea>${button}</main>`,
    );
    assert.equal(await inspect(), "chat");
    assert.deepEqual(await clicks(), []);
  });

  await t.test(
    "VCB-228: full-page Copilot plugin details layouts click Open without weakening ownership",
    async () => {
      const fullPageDetails = `
        <div role="dialog" style="width:0;height:0;overflow:hidden"></div>
        <main aria-label="Microsoft 365 Copilot">
          <div role="main" aria-label="Plugin details">
            <div class="header">
              <div class="title-block">
                <h1>${name}</h1>
                <span>My App, Inc.</span>
              </div>
              <div class="actions">
                ${open}
                <button id="share">Copy link</button>
              </div>
            </div>
            <div class="details">
              <h2>Description</h2>
              <p>Agent details</p>
              <h2>Permissions</h2>
              <p>Permissions overview</p>
            </div>
          </div>
        </main>`;
      await fixture(fullPageDetails);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const sameLevelSectionHeadings = `
        <main aria-label="Microsoft 365 Copilot">
          <div class="header">
            <div role="heading" aria-level="2">${name}</div>
            <div class="actions">${open}</div>
          </div>
          <div role="heading" aria-level="2">Description</div>
          <div role="heading" aria-level="2">Permissions</div>
        </main>`;
      await fixture(sameLevelSectionHeadings);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const headerAndSeparateActionBar = `
        <main aria-label="Microsoft 365 Copilot">
          <div><h1>${name}</h1><span>My App, Inc.</span></div>
          <div class="actions">${open}</div>
          <div><h2>Description</h2><p>Details</p></div>
        </main>`;
      await fixture(headerAndSeparateActionBar);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const landmarkLabelledDirectChat = `
        <main aria-label="Microsoft 365 Copilot">
          <h1>${name}</h1>
          <textarea placeholder="Message Copilot"></textarea>
        </main>`;
      await fixture(landmarkLabelledDirectChat);
      assert.equal(await inspect(), "chat");
      assert.deepEqual(await clicks(), []);

      // Real copilot.cloud.microsoft/plugins?titleId=... layout observed in CI run 47974046675:
      // agent title may be a non-heading span or share a level with body headings below Open
      // ("short description...", "Permissions overview", "Permission to read and access").
      const pluginStoreSpanTitle = `
        <main aria-label="Microsoft Copilot">
          <section aria-label="Plugin details">
            <div class="hero">
              <div class="info">
                <span>${name}</span>
                <span>My App, Inc.</span>
                <div class="actions">${open}<button id="copy" aria-label="Copy link">Copy</button></div>
              </div>
            </div>
            <hr />
            <h2>short description for Fixture Agent</h2>
            <p>full description for Fixture Agent</p>
            <h2>Permissions overview</h2>
            <h3>Permission to read and access</h3>
            <h3>Permission to perform these actions</h3>
            <footer>By using ${name}, you agree to the privacy policy</footer>
          </section>
        </main>`;
      await fixture(pluginStoreSpanTitle);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const pluginStorePeerBodyHeadings = `
        <main aria-label="Microsoft Copilot">
          <div class="hero">
            <div role="heading" aria-level="2">${name}</div>
            <span>My App, Inc.</span>
            <div class="actions">${open}</div>
          </div>
          <div role="heading" aria-level="2">short description for Fixture Agent</div>
          <div role="heading" aria-level="2">Permissions overview</div>
          <div role="heading" aria-level="2">Permission to read and access</div>
          <div role="heading" aria-level="2">Permission to perform these actions</div>
        </main>`;
      await fixture(pluginStorePeerBodyHeadings);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const pluginStoreDialogWithBodyHeadings = `
        <div role="dialog" aria-label="Plugin details">
          <div class="hero">
            <span>${name}</span>
            <span>My App, Inc.</span>
            <div class="actions">${open}</div>
          </div>
          <h2>short description for Fixture Agent</h2>
          <h2>Permissions overview</h2>
          <h3>Permission to read and access</h3>
        </div>`;
      await fixture(pluginStoreDialogWithBodyHeadings);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const srOnlyLandmarkHeading = `
        <main aria-label="Microsoft Copilot">
          <h1 style="position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0,0,0,0)">Microsoft Copilot</h1>
          <div class="hero">
            <h2>${name}</h2>
            <span>My App, Inc.</span>
            <div class="actions">${open}</div>
          </div>
          <h2>Permissions overview</h2>
        </main>`;
      await fixture(srOnlyLandmarkHeading);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      const pluginStoreArticleWithAriaLabel = `
        <main aria-label="Microsoft Copilot">
          <article aria-label="Plugin details">
            <h2>${name}</h2>
            <div class="actions">${open}</div>
            <h2>Permissions overview</h2>
          </article>
        </main>`;
      await fixture(pluginStoreArticleWithAriaLabel);
      assert.equal(await inspect(), "open");
      assert.deepEqual(await clicks(), ["open"]);

      for (const [label, markup] of [
        [
          "wrapped recommendation heading",
          `<main aria-label="Microsoft 365 Copilot"><h1>${name}</h1><div class="rec"><h2>Another agent</h2><div class="actions">${open}</div></div></main>`,
        ],
        [
          "wrapped recommendation text",
          `<main aria-label="Microsoft 365 Copilot"><h1>${name}</h1><div class="rec">Another agent<div class="actions">${open}</div></div></main>`,
        ],
        [
          "two disjoint dialogs",
          `${card(open)}${card("<button>Close</button>", "Notice")}`,
        ],
        [
          "conflicting main heading despite landmark label",
          `<main aria-label="Microsoft 365 Copilot"><h1>Another agent</h1><div class="actions"><button aria-label="Open ${name}">Open</button></div></main>`,
        ],
        [
          "footer mention alone does not own another plugin's Open",
          `<main><section aria-label="Plugin details"><div class="hero"><span>Another agent</span><div class="actions">${open}</div></div><footer>By using ${name}, you agree</footer></section></main>`,
        ],
      ]) {
        await fixture(markup);
        assert.equal(await inspect(), "waiting", label);
        const diagnostic = await page.evaluate(
          `(${check})(${JSON.stringify(name)}, [], true)`,
        );
        assert.match(diagnostic, /^waiting:[a-z0-9_]+$/, label);
        assert.equal(diagnostic.includes(name), false, label);
        assert.equal(diagnostic.includes("Another agent"), false, label);
        assert.deepEqual(await clicks(), [], label);
      }
    },
  );

  for (const [label, markup] of [
    ["wrong agent", card(open, name + " other")],
    ["ambiguous actions", card(open + open)],
    [
      "an SVG heading does not establish card identity",
      `<div role="dialog"><svg role="heading" aria-level="2"><text>${name}</text></svg>${open}</div>`,
    ],
    ["both actions visible", card(open + "<button>Add</button>")],
    [
      "two peer headings in an unlabelled scope",
      `<main><h1>${name}</h1><h1>Another agent</h1>${open}</main>`,
    ],
    [
      "conflicting identity",
      card(`<button aria-label="Open another agent">Open</button>`),
    ],
    [
      "conflicting heading",
      card(`<button aria-label="Open ${name}">Open</button>`, "Another agent"),
    ],
    [
      "another card in the same page",
      `<main><h1>${name}</h1><article><h2>Another agent</h2>${open}</article></main>`,
    ],
    [
      "background behind a modal",
      `<main><h1>${name}</h1>${open}</main>${card("<button>OK</button>", "Consent")}`,
    ],
    [
      "blocked page",
      `<main><h1>Copilot Chat isn’t available</h1></main>${card(open)}`,
    ],
    ["disabled", card("<button disabled>Open</button>")],
    [
      "covered",
      card(open) +
        '<div style="position:fixed;inset:0;background:white"></div>',
    ],
    ["generic chat", "<main><textarea></textarea><button>Open</button></main>"],
  ]) {
    await fixture(markup);
    assert.equal(
      await inspect(),
      label === "blocked page" ? "unavailable" : "waiting",
      label,
    );
    assert.deepEqual(await clicks(), [], label);
  }
});

test("VCB-230: every checked-in agent: script step sets parameters.show_script to true", () => {
  const root = path.join(__dirname, "..");
  let scriptStepCount = 0;
  for (const folder of ["plans", "groups"]) {
    const dir = path.join(root, folder);
    for (const file of readdirSync(dir).filter((f) => f.endsWith(".json"))) {
      const plan = JSON.parse(readFileSync(path.join(dir, file), "utf8"));
      for (const step of plan.steps ?? []) {
        if (step.agent !== "script") continue;
        scriptStepCount += 1;
        assert.equal(
          step.parameters?.show_script,
          true,
          `${folder}/${file} ${step.step_id} must set parameters.show_script = true`,
        );
      }
    }
  }
  assert.ok(scriptStepCount > 0, "Expected checked-in script steps");
});
