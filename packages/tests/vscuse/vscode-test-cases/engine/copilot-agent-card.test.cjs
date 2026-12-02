const assert = require("node:assert/strict");
const { existsSync, readFileSync } = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const { chromium } = require("playwright");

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
  const inspect = (clicked = []) =>
    page.evaluate(
      `(${check})(${JSON.stringify(name)}, ${JSON.stringify(clicked)})`,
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
