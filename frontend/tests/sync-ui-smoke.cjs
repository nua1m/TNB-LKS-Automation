// Run after npm run build. Requires Playwright, or AUTOLKS_PLAYWRIGHT pointing to it.
// Uses only synthetic state and a mocked Qt bridge. No backend requests or tasks.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const http = require("node:http");
const os = require("node:os");
const path = require("node:path");
const { chromium } = require(process.env.AUTOLKS_PLAYWRIGHT || "playwright");

async function main() {
  const root = path.resolve(__dirname, "../../web_ui");
  const server = http.createServer((req, res) => {
    const file = path.resolve(root, "." + (req.url === "/" ? "/index.html" : req.url));
    if (!file.startsWith(root + path.sep) || !fs.existsSync(file)) {
      res.writeHead(404).end(); return;
    }
    res.setHeader("Content-Type", file.endsWith(".js") ? "application/javascript" : file.endsWith(".css") ? "text/css" : "text/html");
    res.end(fs.readFileSync(file));
  });
  await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
  let browser;
  try {
    browser = await chromium.launch({ headless: true, channel: process.env.AUTOLKS_BROWSER_CHANNEL || undefined });
    const page = await browser.newPage();
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    await page.route("**/*", route => route.request().url().startsWith("http://127.0.0.1:") ? route.continue() : route.abort());
    await page.addInitScript(() => {
      const profile = { vendor_id: "test-vendor", vendor_name: "Test Vendor", device_id: "11111111-1111-4111-8111-111111111111",
        features: { lks: true, merge: true, pdf: true, payslip: true } };
      const status = { busy: false, connection: { activated: false, state: "not_activated", message: "Activate this laptop to sync usage metadata." },
        background: { enabled: false, state: "disabled", message: "Off. Sync runs only while the app is open." } };
      const history = { total_runs: 30, unique_sos: 1234, pending_events: 2, review_events: 1, legacy_runs: 1,
        runs: Array.from({ length: 30 }, (_, i) => ({ id: String(i), source_label: `Synthetic input ${i}.xls`, operation: "lks",
          created_at: "2026-12-01T01:00:00Z", processed_sos: 100, billable_sos: 90, repeated_sos: 10,
          output_path: "", delivery_state: i === 0 ? "review" : "acknowledged", review_reason: "Synthetic conflict. Contact support." })) };
      let eventHandler;
      let counter = 0;
      const emit = (action, notify = true) => {
        const event = JSON.stringify({ eventId: `test-${++counter}`, type: "syncChanged", status, action, notify });
        eventHandler(event);
        window.__tnbDispatchEvent(event);
      };
      window.__setAccess = allowed => {
        status.access = { enforced: true, allowed, state: allowed ? "valid" : "expired",
          days_remaining: allowed ? 1 : 0, expires_at: 0,
          features: { ...profile.features, payslip: false },
          message: allowed ? "Offline access: 1 day remaining." : "Offline access expired. Sync to renew." };
        emit("sync", false);
      };
      const bridge = {
        eventEmitted: { connect: handler => { eventHandler = handler; }, disconnect: () => {} },
        getInitialState: callback => callback(JSON.stringify({ profile, defaults: {}, version: "test" })),
        getHistory: (_, callback) => callback(JSON.stringify(history)),
        getSyncStatus: callback => callback(JSON.stringify(status)),
        activateDevice: raw => {
          const input = JSON.parse(raw);
          window.__activationShape = { keys: Object.keys(input).sort(), label: input.label, codeLength: input.code.length };
          status.connection = { activated: true, state: "ready", message: "Synthetic activation complete." };
          emit("activate");
        },
        setBackgroundSync: enabled => {
          status.background = { enabled, state: enabled ? "registered" : "disabled", message: enabled ? "Synthetic task registered." : "Synthetic task disabled." };
          emit("background");
        },
        syncUsageNow: () => emit("sync"),
        copyDeviceId: () => {},
      };
      window.qt = { webChannelTransport: {} };
      window.QWebChannel = function (_, callback) { callback({ objects: { bridge } }); };
    });
    const artifacts = fs.mkdtempSync(path.join(os.tmpdir(), "autolks-sync-ui-"));
    await page.setViewportSize({ width: 1180, height: 720 });
    await page.goto(`http://127.0.0.1:${server.address().port}/`);
    await page.getByRole("button", { name: "History & Usage" }).click();
    await page.getByRole("button", { name: "Activate laptop", exact: true }).click();
    const dialog = page.getByRole("dialog");
    await dialog.locator('input[type="password"]').fill("synthetic_test_activation_code_1234567890123456");
    // Field labels are visual wrappers; choose the editable text input by position.
    await dialog.locator('input:not([readonly]):not([type="password"])').fill("Test laptop");
    await page.getByRole("button", { name: "Activate and sync" }).click();
    await dialog.waitFor({ state: "hidden" });
    assert.equal(await page.getByText("Notice", { exact: true }).count(), 1, "Dual bridge delivery produces one toast");
    assert.deepEqual(await page.evaluate(() => window.__activationShape.keys), ["code", "label"]);
    await page.getByRole("button", { name: "Enable background sync" }).click();
    await page.getByRole("button", { name: "Disable background sync" }).waitFor();
    assert.equal(await page.getByText("Notice", { exact: true }).count(), 2, "A separate action produces one additional toast");
    await page.getByRole("button", { name: "Reactivate", exact: true }).click();
    assert.equal(await dialog.locator('input[type="password"]').inputValue(), "");
    await page.keyboard.press("Escape");
    for (const [width, height] of [[1180, 720], [1440, 900]]) {
      await page.setViewportSize({ width, height });
      const button = await page.getByRole("button", { name: "Disable background sync" }).boundingBox();
      assert.ok(button && button.y + button.height < height, "Sync controls fit the viewport");
      const historyRow = page.getByText("LKS · Synthetic input 0.xls", { exact: true });
      assert.ok(await historyRow.isVisible(), "First history row is visible");
      const layout = await page.evaluate(() => ({ width: document.documentElement.scrollWidth, height: document.documentElement.scrollHeight }));
      assert.ok(layout.width <= width && layout.height <= height, "No page overflow");
      await page.screenshot({ path: path.join(artifacts, `history-${width}.png`) });
    }
    await page.evaluate(() => window.__setAccess(true));
    assert.equal(await page.getByRole("button", { name: "Payslip Generator" }).count(), 0);
    await page.getByRole("button", { name: "LKS Automation" }).click();
    await page.getByText("Offline access: 1 day remaining.", { exact: true }).waitFor();
    await page.evaluate(() => window.__setAccess(false));
    await page.getByText("Offline access expired. Sync to renew.", { exact: true }).waitFor();
    assert.ok(await page.getByRole("button", { name: "Run LKS Automation", exact: true }).isDisabled());
    await page.getByRole("button", { name: "Usage & sync" }).click();
    assert.ok(await page.getByRole("button", { name: "Sync now", exact: true }).isEnabled());
    await page.screenshot({ path: path.join(artifacts, "expired-access.png") });
    assert.deepEqual(errors, []);
    console.log(`Sync UI smoke passed. Screenshots: ${artifacts}`);
  } finally {
    if (browser) await browser.close();
    server.close();
  }
}

main().catch(error => { console.error(error); process.exitCode = 1; });
