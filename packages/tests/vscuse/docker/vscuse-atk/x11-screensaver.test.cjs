const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");

const dockerfile = fs.readFileSync(path.join(__dirname, "Dockerfile"), "utf8");

test("Xvfb disables the default 10-minute screensaver at server startup", () => {
  assert.match(
    dockerfile,
    /\/etc\/supervisor\/conf\.d\/supervisord\.conf/,
    "Dockerfile must patch supervisord.conf so Xvfb starts with screensaver disabled",
  );
  assert.match(
    dockerfile,
    /-s 0 -dpms/,
    "Xvfb must launch with -s 0 -dpms to avoid 600-second screen blanking during long provision/deploy waits",
  );
});

test("x11-setup waits for DISPLAY :99 before running xset", () => {
  assert.match(
    dockerfile,
    /\/usr\/local\/bin\/x11-setup\.sh/,
    "Dockerfile must guard x11-setup.sh against racing Xvfb startup",
  );
  assert.match(
    dockerfile,
    /xset q/,
    "x11-setup.sh must poll X11 readiness with xset q before applying xset/xrdb settings",
  );
});
