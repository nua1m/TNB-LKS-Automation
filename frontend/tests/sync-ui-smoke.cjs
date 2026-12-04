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
    res.setHeader("Content-Type", file.endsWith(".js") ? "application/javascript" : file.endsWith(".css") ? "text/css" : file.endsWith(".svg") ? "image/svg+xml" : "text/html");
    res.end(fs.readFileSync(file));
  });
  await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
  let browser;
  let page;
  const artifacts = process.env.AUTOLKS_SMOKE_ARTIFACTS || fs.mkdtempSync(path.join(os.tmpdir(), "autolks-sync-ui-"));
  fs.mkdirSync(artifacts, { recursive: true });
  try {
    browser = await chromium.launch({ headless: true, channel: process.env.AUTOLKS_BROWSER_CHANNEL || undefined });
    page = await browser.newPage({ timezoneId: "Asia/Kuala_Lumpur" });
    await page.clock.setFixedTime(new Date("2026-12-01T10:00:00+08:00"));
    async function closeDialog(label = "Done") {
      const modal = page.getByRole("dialog");
      await modal.getByRole("button", { name: label, exact: true }).click();
      await modal.waitFor({ state: "hidden" });
    }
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
          created_at: i < 15 ? "2026-12-01T01:00:00Z" : "2026-11-30T01:00:00Z", processed_sos: 100, billable_sos: 90, repeated_sos: 10,
          summary: i === 0 ? { "Processed SOs": 100, "Duplicate SOs skipped": 3, "Rows needing review": 2 } : null,
          tras_by_date: i === 0 ? { "01 Dec 2026": 2 } : null,
          output_path: "", delivery_state: i === 0 ? "review" : "acknowledged", review_reason: "Synthetic conflict. Contact support." })) };
      let eventHandler;
      let counter = 0;
      window.__snapshotReads = 0;
      window.__emitDesktop = payload => {
        const event = JSON.stringify({ eventId: `test-${++counter}`, ...payload });
        eventHandler(event);
        window.__tnbDispatchEvent(event);
      };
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
        uiReady: () => { window.__uiReady = true; },
        eventEmitted: { connect: handler => { eventHandler = handler; }, disconnect: () => {} },
        getInitialState: callback => callback(JSON.stringify({ profile, defaults: {
          calcPath: "C:\\Synthetic\\TNBGAJICALCULATION.xlsx", masterPath: "C:\\Synthetic\\Workers.xlsx",
        }, version: "test" })),
        requestSnapshot: (requestId, includeHistory, _, month) => {
          ++window.__snapshotReads;
          const runs = month ? history.runs.filter(run => {
            const date = new Date(run.created_at);
            return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}` === month;
          }) : history.runs;
          window.__emitDesktop({ type: "snapshotLoaded", requestId, status, history: includeHistory ? {
            ...history, runs, total_runs: runs.length, unique_sos: runs.length * 90,
          } : null });
        },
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
        pickFile: (kind, callback) => {
          window.__pickedKind = kind;
          callback("C:\\Synthetic\\input.xls");
        },
        pickLksFiles: callback => callback(JSON.stringify(["C:\\Synthetic\\LKS 1.xlsm"])),
        startPayslip: raw => {
          window.__startedPayslip = JSON.parse(raw);
          window.__emitDesktop({ type: "runCompleted", module: "payslip", result: {
            outputDir: "C:\\Synthetic\\Payslips", generatedXlsxCount: 4, generatedPdfCount: 4,
            warnings: [], pdfFailures: [], claimSummary: null,
          } });
        },
        checkUpdates: () => window.__emitDesktop({ type: "toast", message: "Already up to date." }),
      };
      window.qt = { webChannelTransport: {} };
      window.QWebChannel = function (_, callback) { callback({ objects: { bridge } }); };
    });

    await page.setViewportSize({ width: 1180, height: 720 });
    await page.goto(`http://127.0.0.1:${server.address().port}/`);
    await page.waitForFunction(() => window.__uiReady === true);
    const sidebar = page.locator("aside");
    await sidebar.getByRole("img", { name: "AutoLKS" }).waitFor();
    const logoFits = await sidebar.getByRole("img", { name: "AutoLKS" }).evaluate(async node => {
      await node.decode();
      return node.naturalWidth > 0 && node.getBoundingClientRect().right <= node.parentElement.getBoundingClientRect().right;
    });
    assert.ok(logoFits, "Canva wordmark loads and fits the sidebar");
    assert.equal(await sidebar.getByText("Version test").count(), 0, "Version is not shown in the sidebar");
    assert.equal(await sidebar.getByRole("button", { name: "Account" }).locator("svg").count(), 1, "Account has an icon");
    for (const title of ["Create LKS", "Create Payslips", "Combine LKS", "Export PDFs"]) {
      await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: title, exact: true }).click();
      assert.equal(await page.getByRole("region", { name: "Run log" }).count(), 0, `${title}: technical log starts collapsed`);
      if (title === "Create LKS") {
        assert.equal(await page.getByText("Run numbers").count(), 0, "Empty results do not show technical counters");
      }
      await page.getByRole("button", { name: "Run log" }).click();
      const log = await page.getByRole("region", { name: "Run log" }).boundingBox();
      assert.ok(log && log.height > 50 && log.y + log.height <= 720, `${title}: log fits minimum window`);
      await page.screenshot({ path: path.join(artifacts, `${title.split(' ')[0].toLowerCase()}-1180.png`) });
    }
    const smallScreenActions = {
      "Create LKS": "Create LKS", "Create Payslips": "Create payslips", "Combine LKS": "Combine LKS",
      "Export PDFs": "Create PDFs", Activity: "Refresh", Account: "Activate laptop",
    };
    for (const [title, action] of Object.entries(smallScreenActions)) {
      await page.setViewportSize({ width: 1024, height: 660 });
      await page.getByRole("button", { name: title, exact: true }).first().click();
      const layout = await page.evaluate(() => ({ width: document.documentElement.scrollWidth, height: document.documentElement.scrollHeight }));
      assert.ok(layout.width <= 1024 && layout.height <= 660, `${title}: no page overflow on a small laptop`);
      const actionBox = await page.getByRole("main").getByRole("button", { name: action, exact: true }).first().boundingBox();
      assert.ok(actionBox && actionBox.y >= 0 && actionBox.y + actionBox.height <= 660, `${title}: primary action is in view`);
      if (title === "Combine LKS") {
        const logBox = await page.getByRole("region", { name: "Run log" }).boundingBox();
        assert.ok(logBox && logBox.height >= 150 && logBox.y + logBox.height <= 660, "Combine LKS log has usable space");
      }
      await page.screenshot({ path: path.join(artifacts, `${title.replaceAll(' ', '-').toLowerCase()}-1024.png`) });
    }
    for (const [title, action] of Object.entries(smallScreenActions)) {
      await page.setViewportSize({ width: 620, height: 340 });
      if (title === "Account") {
        await page.getByRole("button", { name: "Account", exact: true }).click();
      } else {
        await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: title, exact: true }).first().click();
      }
      const layout = await page.evaluate(() => ({ width: document.documentElement.scrollWidth, height: document.documentElement.scrollHeight }));
      assert.ok(layout.width <= 620 && layout.height <= 340, `${title}: no page overflow at quarter-screen size`);
      const primaryAction = page.getByRole("main").getByRole("button", { name: action, exact: true }).first();
      await primaryAction.scrollIntoViewIfNeeded();
      const actionBox = await primaryAction.boundingBox();
      assert.ok(actionBox && actionBox.y >= 0 && actionBox.y + actionBox.height <= 340, `${title}: primary action is reachable at quarter-screen size`);
      await page.screenshot({ path: path.join(artifacts, `${title.replaceAll(' ', '-').toLowerCase()}-620.png`) });
    }
    await page.setViewportSize({ width: 1180, height: 720 });
    await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: "Create Payslips" }).click();
    const sourceModes = page.getByRole("group", { name: "Payslip source" });
    assert.equal(await sourceModes.getByRole("button", { name: "Use calculation workbook" }).getAttribute("aria-pressed"), "true");
    assert.equal(await page.getByText("Filled calculation workbook").count(), 1);
    assert.equal(await page.getByText("LKS files", { exact: true }).count(), 0);
    await page.getByRole("main").getByRole("button", { name: "Browse" }).first().click();
    await page.getByRole("button", { name: "Payment date" }).click();
    await page.screenshot({ path: path.join(artifacts, "payment-date-picker.png") });
    await page.getByRole("dialog").getByRole("button", { name: "Next month" }).click();
    await page.getByRole("dialog").getByRole("button", { name: "Previous month" }).click();
    await page.getByRole("dialog").getByRole("button", { name: /15 .* 2026/ }).click();
    assert.ok((await page.getByRole("button", { name: "Payment date" }).textContent()).includes("15"));
    await page.getByRole("button", { name: "Payment date" }).click();
    await page.getByRole("dialog").getByRole("button", { name: "Today" }).click();
    await page.getByRole("main").getByRole("button", { name: "Create payslips", exact: true }).click();
    assert.deepEqual(await page.evaluate(() => window.__startedPayslip.lksPaths), []);
    assert.equal(await page.evaluate(() => window.__startedPayslip.calcPath), "C:\\Synthetic\\input.xls");
    await sourceModes.getByRole("button", { name: "Calculate from LKS" }).click();
    await page.screenshot({ path: path.join(artifacts, "payslip-lks-mode.png") });
    assert.equal(await page.getByText("Filled calculation workbook").count(), 0);
    assert.equal(await page.getByText("LKS files", { exact: true }).count(), 1);
    await page.getByRole("button", { name: "Add files" }).click();
    await page.getByRole("main").getByRole("button", { name: "Create payslips", exact: true }).click();
    assert.deepEqual(await page.evaluate(() => window.__startedPayslip.lksPaths), ["C:\\Synthetic\\LKS 1.xlsm"]);
    assert.equal(await page.evaluate(() => window.__startedPayslip.calcPath), "C:\\Synthetic\\TNBGAJICALCULATION.xlsx");
    await sourceModes.getByRole("button", { name: "Use calculation workbook" }).click();
    await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: "Export PDFs" }).click();
    await page.evaluate(() => window.__emitDesktop({ type: "runCompleted", module: "pdf", result: {
      output_dir: "C:\\Synthetic\\PDF Exports", summary_path: "C:\\Synthetic\\Summary.pdf",
      claim_path: "C:\\Synthetic\\Claim.pdf", attachment_paths: ["C:\\Synthetic\\Att.pdf"],
      summary_dates: 3, claim_sos: 90, attachment_sos: 90,
    } }));
    await page.getByText("PDFs ready", { exact: true }).waitFor();
    await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: "Combine LKS" }).click();
    await page.evaluate(() => window.__emitDesktop({ type: "runCompleted", module: "merge", result: {
      paths: ["C:\\Synthetic\\Combined.xlsm"], backupPaths: ["C:\\Synthetic\\Backup.xlsm"],
      uniqueSos: 90, duplicatesSkipped: 2, trasCount: 1,
    } }));
    await page.getByText("Combined LKS ready").waitFor();
    const mergeLogBox = await page.getByRole("region", { name: "Run log" }).boundingBox();
    assert.ok(mergeLogBox && mergeLogBox.height >= 150, "Combine LKS log still fits after a result");
    await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: "Create Payslips" }).click();
    await page.evaluate(() => window.__emitDesktop({ type: "runCompleted", module: "payslip", result: {
      outputDir: "C:\\Synthetic\\Payslips", generatedXlsxCount: 4, generatedPdfCount: 4,
      warnings: [], pdfFailures: [], claimSummary: null,
    } }));
    await page.getByText("Payslips ready", { exact: true }).waitFor();
    assert.ok(await page.getByRole("button", { name: "Open payslip folder" }).last().isEnabled());
    await page.getByRole("button", { name: "Create LKS", exact: true }).first().click();
    await page.keyboard.press("Control+o");
    assert.equal(await page.evaluate(() => window.__pickedKind), "lksInput", "Ctrl+O opens the current module's picker");
    const snapshotReads = await page.evaluate(() => window.__snapshotReads);
    await page.keyboard.press("F1");
    await page.getByRole("dialog").waitFor();
    assert.equal(await page.evaluate(() => window.__snapshotReads), snapshotReads, "Opening information does not trigger disk reads");
    await page.getByRole("button", { name: "Check Updates", exact: true }).click();
    assert.equal(await page.getByText("Already up to date.", { exact: true }).count(), 1);
    const toastAboveDialog = await page.getByText("Already up to date.", { exact: true }).evaluate(el => {
      // Toasts intentionally ignore pointer events. Compare stacking contexts instead.
      return Number(getComputedStyle(el.closest('[role="status"]')).zIndex) >
        Number(getComputedStyle(document.querySelector('[role="dialog"]')).zIndex);
    });
    assert.ok(toastAboveDialog, "Update notification sits above the dialog overlay");
    await page.screenshot({ path: path.join(artifacts, "information.png") });
    await closeDialog();
    await page.getByText("Already up to date.", { exact: true }).waitFor({ state: "hidden" });
    await page.evaluate(() => {
      window.__emitDesktop({ type: "runStarted", module: "lks" });
      for (let i = 0; i < 5000; i++) window.__emitDesktop({ type: "log", module: "lks", message: `SO progress ${i}` });
      window.__emitDesktop({ type: "runCompleted", module: "lks", result: { aborted: false, summary: { "Processed SOs": 5000 } } });
    });
    const logText = await page.getByRole("region", { name: "Run log" }).innerText();
    assert.equal((logText.match(/SO progress /g) || []).length, 5000, "Batched dual-delivered logs lose no lines and have no duplicates");
    assert.ok(logText.indexOf('SO progress 4999') < logText.indexOf('Run completed.'), "Completion follows all log messages");
    await page.evaluate(() => {
      window.__emitDesktop({ type: "runStarted", module: "lks" });
      window.__emitDesktop({ type: "runCompleted", module: "lks", result: {
        aborted: false, outputPath: "C:\\Synthetic\\LKS.xlsm", generatedInputPath: "C:\\Synthetic\\Raw.xlsx",
        summary: { "Processed SOs": 900, "Rows needing review": 7, "Duplicate SOs skipped": 12 },
        trasByDate: Object.fromEntries(Array.from({ length: 31 }, (_, i) => [`${i + 1} Dec 2026`, 2])),
      } });
    });
    await page.getByText("7 rows to review").waitFor();
    assert.ok(await page.getByRole("button", { name: "Open LKS" }).isEnabled());
    assert.equal(await page.getByText("TRAS by date").count(), 0, "Long TRAS list is outside the fixed result card");
    const resultContent = page.getByText("3. Review and open").locator("xpath=../following-sibling::div");
    const resultFits = await resultContent.evaluate(node => node.scrollHeight <= node.clientHeight + 1);
    assert.ok(resultFits, "Result content fits without an internal scrollbar");
    await page.getByRole("button", { name: "View all counts and TRAS dates" }).click();
    await page.getByRole("dialog").getByText("LKS run counts").waitFor();
    await page.getByRole("dialog").getByText("Duplicate SOs").waitFor();
    await page.getByRole("dialog").getByText("31 Dec 2026").waitFor();
    await closeDialog();
    await page.screenshot({ path: path.join(artifacts, "lks-ready.png") });
    await page.getByRole("button", { name: "Information", exact: true }).click();
    await page.getByRole("dialog").waitFor();
    await closeDialog();
    await page.getByText("LKS workbook generated.", { exact: true }).first().waitFor({ state: "hidden" });
    await page.getByRole("button", { name: "Account", exact: true }).click();
    await page.getByText("Connection & access").waitFor();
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
    await closeDialog("Close");
    for (const [width, height] of [[1180, 720], [1440, 900]]) {
      await page.setViewportSize({ width, height });
      const button = await page.getByRole("button", { name: "Disable background sync" }).boundingBox();
      assert.ok(button && button.y + button.height < height, "Account controls fit the viewport");
      await page.screenshot({ path: path.join(artifacts, `account-${width}.png`) });
    }
    await page.getByRole("navigation", { name: "Workspace" }).getByRole("button", { name: "Activity" }).click();
    assert.equal(await page.getByRole("button", { name: "Sync now" }).count(), 0, "Activity contains no connection controls");
    assert.equal(await page.getByRole("button", { name: "Activity month" }).textContent(),
      await page.evaluate(() => new Date().toLocaleDateString("en-MY", { month: "long", year: "numeric" })));
    await page.getByRole("button", { name: "Activity month" }).click();
    const monthPicker = page.getByRole("group", { name: "Choose month" });
    await monthPicker.waitFor();
    const pickerBox = await monthPicker.boundingBox();
    assert.ok(pickerBox && pickerBox.height < 320, "Month picker has a bounded height");
    await page.screenshot({ path: path.join(artifacts, "activity-month-picker.png") });
    await monthPicker.getByRole("button", { name: "Previous year" }).click();
    await monthPicker.getByRole("button", { name: "Jan 2025" }).waitFor();
    await monthPicker.getByRole("button", { name: "Next year" }).click();
    await monthPicker.getByRole("button", { name: "Dec 2026" }).click();
    await monthPicker.waitFor({ state: "hidden" });
    for (const [width, height] of [[1180, 720], [1440, 900]]) {
      await page.setViewportSize({ width, height });
      const historyRow = page.getByRole("button", { name: "View summary for Synthetic input 0.xls" });
      await historyRow.waitFor({ state: "visible" });
      assert.ok(await historyRow.isVisible(), "First history row is visible");
      assert.equal(await page.getByRole("region", { name: "Run log" }).count(), 0);
      const layout = await page.evaluate(() => ({ width: document.documentElement.scrollWidth, height: document.documentElement.scrollHeight }));
      assert.ok(layout.width <= width && layout.height <= height, "No page overflow");
      await page.screenshot({ path: path.join(artifacts, `history-${width}.png`) });
    }
    assert.ok(await page.getByRole("region", { name: /1 Dec 2026/ }).isVisible());
    assert.equal(await page.getByRole("region", { name: /30 Nov 2026/ }).count(), 0);
    await page.getByRole("button", { name: "View summary for Synthetic input 0.xls" }).click();
    await page.getByText("Duplicate SOs").waitFor();
    await page.getByRole("button", { name: "View all counts and TRAS dates" }).click();
    await page.getByRole("dialog").getByText("TRAS by date").waitFor();
    await page.getByRole("dialog").getByText("01 Dec 2026").waitFor();
    await closeDialog();
    await page.getByRole("button", { name: "View summary for Synthetic input 1.xls" }).click();
    await page.getByText("A full summary was not saved for this older run.", { exact: false }).waitFor();
    await page.getByRole("button", { name: "View all counts", exact: true }).click();
    await page.getByRole("dialog").getByText("TRAS dates were not saved for this older run.").waitFor();
    await closeDialog();
    await page.setViewportSize({ width: 1180, height: 720 });
    await page.getByRole("button", { name: "Activity type" }).click();
    const actionPicker = page.getByRole("group", { name: "Choose action" });
    const actionBox = await actionPicker.boundingBox();
    assert.ok(actionBox && actionBox.height < 280 && actionBox.y + actionBox.height < 720, "Action picker fits the minimum test viewport");
    await page.screenshot({ path: path.join(artifacts, "activity-action-picker.png") });
    await actionPicker.getByRole("button", { name: "Payslips" }).click();
    await actionPicker.waitFor({ state: "hidden" });
    assert.equal(await page.getByRole("button", { name: "Activity type" }).textContent(), "Payslips");
    await page.getByText("No runs match this action.").waitFor();
    await page.getByRole("button", { name: "Activity type" }).click();
    await page.keyboard.press("Escape");
    await page.getByRole("group", { name: "Choose action" }).waitFor({ state: "hidden" });
    await page.getByRole("button", { name: "Activity type" }).click();
    await page.getByRole("group", { name: "Choose action" }).getByRole("button", { name: "All actions" }).click();
    await page.getByRole("button", { name: "View summary for Synthetic input 0.xls" }).waitFor();
    await page.getByRole("button", { name: "Activity month" }).click();
    await page.getByRole("group", { name: "Choose month" }).getByRole("button", { name: "Nov 2026" }).click();
    await page.getByRole("region", { name: /30 Nov 2026/ }).waitFor();
    assert.equal(await page.getByRole("region", { name: /1 Dec 2026/ }).count(), 0);
    await page.evaluate(() => window.__setAccess(true));
    assert.equal(await page.getByRole("button", { name: "Create Payslips" }).count(), 0);
    await page.getByRole("button", { name: "Create LKS", exact: true }).first().click();
    await page.getByText("Offline access: 1 day remaining.", { exact: true }).waitFor();
    await page.evaluate(() => window.__setAccess(false));
    await page.getByText("Offline access expired. Sync to renew.", { exact: true }).waitFor();
    assert.ok(await page.getByRole("main").getByRole("button", { name: "Create LKS", exact: true }).isDisabled());
    await page.getByRole("button", { name: "Open account" }).click();
    assert.ok(await page.getByRole("button", { name: "Sync now", exact: true }).isEnabled());
    await page.screenshot({ path: path.join(artifacts, "expired-access.png") });
    await page.evaluate(() => {
      for (const message of ["First notice", "Second notice", "Third notice"])
        window.__emitDesktop({ type: "toast", level: "info", message });
      window.__emitDesktop({ type: "toast", level: "error", message: "Important failure" });
      window.__emitDesktop({ type: "toast", level: "success", message: "Later success" });
    });
    assert.ok(await page.getByRole("status").last().locator(":scope > div").count() <= 2, "At most two notices remain visible");
    await page.getByRole("alert").getByText("Important failure").waitFor();
    await page.evaluate(() => window.__emitDesktop({ type: "runFailed", module: "lks", message: "Synthetic workbook error" }));
    const failure = page.getByRole("dialog");
    await failure.getByText("Synthetic workbook error", { exact: true }).waitFor();
    await failure.getByRole("button", { name: "Contact support" }).click();
    await page.getByRole("dialog").getByText("App Information", { exact: true }).waitFor();
    assert.deepEqual(errors, []);
    console.log(`Sync UI smoke passed. Screenshots: ${artifacts}`);
  } catch (error) {
    if (page) {
      await page.screenshot({ path: path.join(artifacts, "failure.png") }).catch(() => {});
      console.error("Visible dialogs:", await page.getByRole("dialog").allTextContents().catch(() => []));
    }
    throw error;
  } finally {
    if (browser) await browser.close();
    server.close();
  }
}

main().catch(error => { console.error(error); process.exitCode = 1; });
