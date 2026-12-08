'use strict';

const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const assert = require('node:assert/strict');
const { createRequire } = require('node:module');
const { spawnSync } = require('node:child_process');

function assertEmbeddedShieldIcon(executable, icon) {
  const pe = executable.readUInt32LE(0x3c);
  const optional = pe + 24;
  assert.equal(executable.readUInt16LE(optional), 0x20b, 'Expected Windows x64 PE image');
  const sections = optional + executable.readUInt16LE(pe + 20);
  function fileOffset(rva) {
    for (let i = 0; i < executable.readUInt16LE(pe + 6); i++) {
      const section = sections + i * 40;
      const start = executable.readUInt32LE(section + 12);
      const size = executable.readUInt32LE(section + 16);
      if (rva >= start && rva < start + size) return executable.readUInt32LE(section + 20) + rva - start;
    }
    throw new Error('Icon resource address is outside the executable sections');
  }
  const resources = fileOffset(executable.readUInt32LE(optional + 112 + 2 * 8));
  function entries(relative) {
    const base = resources + relative;
    const count = executable.readUInt16LE(base + 12) + executable.readUInt16LE(base + 14);
    return Array.from({ length: count }, (_, i) => ({ id: executable.readUInt32LE(base + 16 + i * 8),
      value: executable.readUInt32LE(base + 20 + i * 8) }));
  }
  function images(value) {
    if (value & 0x80000000) return entries(value & 0x7fffffff).flatMap(entry => images(entry.value));
    const data = resources + value;
    const start = fileOffset(executable.readUInt32LE(data));
    return [executable.subarray(start, start + executable.readUInt32LE(data + 4))];
  }
  const root = entries(0);
  assert(root.some(entry => entry.id === 14), 'Launcher must contain a Windows icon group');
  const icons = root.find(entry => entry.id === 3);
  assert(icons, 'Launcher must contain icon image resources');
  const embedded = images(icons.value);
  assert.equal(icon.readUInt16LE(2), 1);
  for (let i = 0; i < icon.readUInt16LE(4); i++) {
    const entry = 6 + i * 16;
    const start = icon.readUInt32LE(entry + 12);
    const frame = icon.subarray(start, start + icon.readUInt32LE(entry + 8));
    assert(embedded.some(image => image.equals(frame)), 'Every supplied shield icon size must be embedded unchanged');
  }
}

async function main() {
  const appDir = path.resolve(process.argv[2]);
  assert.equal(process.platform, 'win32');
  assert.equal(process.arch, 'x64');
  assert(Number(process.versions.node.split('.')[0]) >= 24, 'Bundled Node must support the validated Node 24 baseline');
  process.env.PLAYWRIGHT_BROWSERS_PATH = path.join(appDir, 'browsers');
  const requireApp = createRequire(path.join(appDir, 'package.json'));
  for (const name of ['exceljs', 'jszip', 'playwright']) {
    const relative = path.relative(path.join(appDir, 'node_modules'), requireApp.resolve(name));
    assert(relative && !relative.startsWith('..') && !path.isAbsolute(relative), `${name} must be bundled, not resolved from the workstation`);
  }
  const ExcelJS = requireApp('exceljs');
  const { chromium } = requireApp('playwright');
  const { COMMISSION_REQUIRED_HEADERS, loadWorkbook } = requireApp('./app/workbook');
  const temporary = fs.mkdtempSync(path.join(os.tmpdir(), 'commission-installed-smoke-'));
  let browser;
  let desktop, desktopServer, desktopService;
  try {
    const headers = COMMISSION_REQUIRED_HEADERS;
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Commission');
    const values = { '%': 0.1, 'Company': 'Synthetic company', 'Project ID': 101,
      'Project/Ticket': 'Synthetic project', 'Invoice #': 'SYNTHETIC-1',
      'Inv Amt (Pretax)': { formula: '1+1', result: 2 },
      'Comm': { formula: '1*0', result: 0 } };
    sheet.addTable({ name: 'Table1', ref: 'A1', headerRow: true, totalsRow: true,
      columns: headers.map(name => ({ name, ...(name === 'Comm' ? { totalsRowFunction: 'sum' } : {}) })),
      rows: [headers.map(name => values[name] ?? null)] });
    const history = workbook.addWorksheet('Paid to Emp 2026');
    history.addRow(['Invoice #', 'Paycheck Date']); history.addRow(['SYNTHETIC-PAID', 'Synthetic marker']);
    const target = path.join(temporary, 'Synthetic.xlsx'); await workbook.xlsx.writeFile(target);
    const backup = path.join(temporary, 'Original.xlsx'); fs.copyFileSync(target, backup);
    const payload = path.join(temporary, 'write.json');
    fs.writeFileSync(payload, JSON.stringify({ workbookPath: target, backupPath: backup,
      existingRowUpdates: [{ rowNumber: 2, projectID: 101, invoice: 'SYNTHETIC-1', changes: [
        { field: 'Inv Amt (Pretax)', newValue: 123.45 }, { field: 'Invoice Date', newValue: '2026-01-02T00:00:00.000Z' },
        { field: 'Paid Amt (Pretax)', newValue: 123.45 }, { field: 'Paid Date', newValue: '2026-01-03T00:00:00.000Z' },
      ] }] }));
    const writer = spawnSync(process.execPath, [path.join(appDir, 'app', 'xlsx-writer.js'), payload], { encoding: 'utf8' });
    assert.equal(writer.status, 0, writer.stderr || writer.stdout);
    const saved = await loadWorkbook(target);
    assert.equal(saved.getWorksheet('Commission').getCell(2, headers.indexOf('Inv Amt (Pretax)') + 1).value, 123.45);
    assert.equal(saved.getWorksheet('Paid to Emp 2026').getCell('A2').value, 'SYNTHETIC-PAID');
    const executable = chromium.executablePath();
    assert(fs.existsSync(executable), 'Compatible Chromium must be present');
    const relative = path.relative(path.join(appDir, 'browsers'), executable);
    assert(relative && !relative.startsWith('..') && !path.isAbsolute(relative), 'Browser must come from the bundled folder');
    browser = await chromium.launch({ headless: true, executablePath: executable });
    const page = await browser.newPage();
    await page.setContent('<h1>Packaged browser ready</h1>');
    assert.equal(await page.textContent('h1'), 'Packaged browser ready');
    await require('./smoke-ui').smokeUi(browser, requireApp);
    const launcher = fs.readFileSync(path.join(appDir, 'PHDTech Commission Tool.exe'));
    assertEmbeddedShieldIcon(launcher, fs.readFileSync(path.join(appDir, 'app', 'ui', 'assets', 'phdtech.ico')));
    const pe = launcher.readUInt32LE(0x3c);
    assert.equal(launcher.readUInt32LE(pe), 0x4550, 'Launcher must be a Windows PE executable');
    assert.equal(launcher.readUInt16LE(pe + 24 + 68), 2, 'Launcher must use the GUI subsystem, without a console');
    desktopService = requireApp('./app/gui-service').createGuiService({ initialize: async () => false });
    await desktopService.initialize();
    desktopServer = await requireApp('./app/gui-server').createGuiServer(desktopService);
    desktop = await requireApp('./app/gui').launchDesktopWindow(chromium, path.join(temporary, 'Desktop UI profile'), desktopServer.url);
    const desktopPage = desktop.pages()[0] || await desktop.waitForEvent('page', { timeout: 15000 });
    await desktopPage.waitForSelector('#workbook-heading');
    assert.equal(await desktopPage.title(), 'PHDTech · Commission Tool');
    assert.equal(desktop.pages().length, 1, 'Desktop launcher must open one app window without an extra blank tab');
    await desktop.close(); desktop = null;
    await desktopServer.close(); desktopServer = null;
    await desktopService.close(); desktopService = null;
    console.log('Native GUI executable and visible Chromium desktop-window startup passed.');
    console.log(JSON.stringify({ appVersion: requireApp('./package.json').version, node: process.version,
      playwright: requireApp('playwright/package.json').version, chromium: browser.version(), result: 'passed' }));
  } finally {
    if (desktop) await desktop.close();
    if (desktopServer) await desktopServer.close();
    if (desktopService) await desktopService.close();
    if (browser) await browser.close();
    fs.rmSync(temporary, { recursive: true, force: true });
  }
}

main().catch(error => { console.error(error.stack || error.message); process.exitCode = 1; });
