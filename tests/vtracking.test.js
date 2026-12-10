import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { computeSettlement } from '../src/core/billingMath.js';
import { exportContinuedWorkbook, parseSupplierWorkbook } from '../src/core/excelProcessor.js';
import { downloadAndRestoreFromDrive, listDriveBackups, performFullBackupSync } from '../src/core/googleDriveSync.js';
import { LedgerStore } from '../src/core/ledgerStore.js';

async function createSampleSupplierInvoice(filePath, { invoiceNo, date, consignee, items, received, corruptRow1Amount = false }) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Invoice');

  ws.mergeCells('A1:I1');
  ws.getCell('A1').value = 'Top Qualitee - ZHENG FA INDUSTRY FZE';
  ws.getCell('G3').value = `INVOICE NO. ${invoiceNo}`;
  ws.getCell('G4').value = `Date: ${date}`;
  ws.getCell('A5').value = `Consignee Company: ${consignee}`;

  ws.getRow(9).values = ['S/N', 'Product', 'Density/Color', 'SIZE', 'Price', 'QTY', 'Amount', 'DISC', 'Amount After Disc'];

  let totalQty = 0;
  let totalAmt = 0;
  let r = 10;
  items.forEach((it, idx) => {
    const amt = corruptRow1Amount && idx === 0 ? it.price * it.qty + 1000 : it.price * it.qty;
    const after = amt * it.disc;
    ws.getRow(r).values = [idx + 1, 'Foam', it.desc, it.size, it.price, it.qty, amt, it.disc, after];
    totalQty += it.qty;
    totalAmt += after;
    r += 1;
  });

  ws.getRow(r).values = [null, null, null, null, null, totalQty, totalAmt, null, totalAmt];
  r += 1;
  ws.getCell(`H${r}`).value = 'TOTAL:';
  ws.getCell(`I${r}`).value = totalAmt;
  r += 1;
  ws.getCell(`H${r}`).value = 'Total Received:';
  ws.getCell(`I${r}`).value = received ?? null;
  r += 1;
  ws.getCell(`H${r}`).value = 'Total Unpaid:';
  ws.getCell(`I${r}`).value = received !== null ? totalAmt - received : null;

  // Footer merged blocks (to verify Option A merge shifting!)
  const bankRow = r + 3;
  ws.mergeCells(`A${bankRow}:E${bankRow}`);
  ws.getCell(`A${bankRow}`).value = 'Account Number: 012 651 6681 | WEMA BANK';
  const signRow = r + 5;
  ws.mergeCells(`A${signRow}:C${signRow}`);
  ws.getCell(`A${signRow}`).value = 'COMPANY SIGN/DATE';

  await wb.xlsx.writeFile(filePath);
}

test('exact handwritten calculation (14,047,180 -> 11,994,385.98)', () => {
  const res = computeSettlement({
    grossTotal: 14047180,
    discountPct: 6,
    rebatePct: 14,
    vatPct: 7.5,
    transportation: 500000,
    previousBalance: 0,
    amountPaid: 0,
  });
  assert.equal(res.discountAmount, 842830.80);
  assert.equal(res.afterDiscount, 13204349.20);
  assert.equal(res.rebateAmount, 1848608.89);
  assert.equal(res.afterRebate, 11355740.31);
  assert.equal(res.vatAmount, 138645.67);
  assert.equal(res.afterVat, 11494385.98);
  assert.equal(res.finalAmount, 11994385.98);
});

test('parse, math-audit, Option A export, customer debt, revision & Drive backup/restore', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'vtracking-test-'));
  const driveDir = path.join(tmpDir, 'FakeGoogleDrive');
  fs.mkdirSync(driveDir, { recursive: true });

  const championXlsx = path.join(tmpDir, 'champion.xlsx');
  const kelechiXlsx = path.join(tmpDir, 'kelechi.xlsx');
  const badXlsx = path.join(tmpDir, 'bad.xlsx');

  await createSampleSupplierInvoice(championXlsx, {
    invoiceNo: 'ZF261121-3',
    date: '11/20/2026',
    consignee: 'CHAMPION',
    received: 11000000,
    items: [
      { desc: 'D25 LEMON', size: '108*75*44', price: 821100, qty: 2, disc: 1 },
      { desc: 'D25 LEMON', size: '72*75*44', price: 547200, qty: 1, disc: 1 },
      { desc: 'D22 BLACK', size: '108*75*44', price: 687000, qty: 7, disc: 1 },
      { desc: 'D22 ARMY GREEN', size: '108*75*44', price: 687000, qty: 4, disc: 1 },
      { desc: 'D22 BLACK', size: '88*75*44', price: 560000, qty: 4, disc: 1 },
      { desc: 'D22 BLACK', size: '72*75*44', price: 457800, qty: 3, disc: 1 },
      { desc: 'D19 ASH', size: '84*75*44', price: 478950, qty: 1, disc: 1 },
      { desc: 'D14 ASH', size: '84*75*44', price: 330150, qty: 2, disc: 1 },
      { desc: 'D14 ASH(FOC)', size: '84*75*44', price: 0, qty: 1, disc: 0 },
    ],
  });

  await createSampleSupplierInvoice(kelechiXlsx, {
    invoiceNo: 'ZF261121-4',
    date: '11/21/2026',
    consignee: 'KELECHI',
    received: null,
    items: [
      { desc: 'D22 BLACK', size: '84*75*44', price: 534600, qty: 2, disc: 1 },
      { desc: 'D22 BLACK', size: '72*75*44', price: 457800, qty: 8, disc: 1 },
      { desc: 'D22 BLACK', size: '54*75*44', price: 343500, qty: 3, disc: 1 },
      { desc: 'D25 LEMON', size: '84*75*44', price: 638600, qty: 5, disc: 1 },
      { desc: 'D14 ASH', size: '72*75*44', price: 282610, qty: 13, disc: 1 },
    ],
  });

  await createSampleSupplierInvoice(badXlsx, {
    invoiceNo: 'ZF-BAD-1',
    date: '11/22/2026',
    consignee: 'TEST',
    received: 0,
    corruptRow1Amount: true,
    items: [{ desc: 'D22 BLACK', size: '72*75*44', price: 457800, qty: 2, disc: 1 }],
  });

  const parsedChamp = await parseSupplierWorkbook(championXlsx);
  assert.equal(parsedChamp.audit.ok, true);
  assert.equal(parsedChamp.declaredTotal, 14499050);
  assert.equal(parsedChamp.declaredReceived, 11000000);

  const parsedBad = await parseSupplierWorkbook(badXlsx);
  assert.equal(parsedBad.audit.ok, false);
  assert.ok(parsedBad.audit.errors.length >= 1);

  const store = new LedgerStore(path.join(tmpDir, 'data'));
  const champRecord = store.saveInvoice({
    invoiceNo: parsedChamp.invoiceNo,
    invoiceDate: parsedChamp.invoiceDate,
    customerName: parsedChamp.consignee,
    grossTotal: parsedChamp.declaredTotal,
    discountPct: 6,
    rebatePct: 14,
    vatPct: 7.5,
    transportation: 500000,
    amountPaid: parsedChamp.declaredReceived,
    items: parsedChamp.items,
    audit: parsedChamp.audit,
  });

  assert.equal(champRecord.settlement.finalAmount, 12364137.64);
  assert.equal(champRecord.settlement.currentBalance, 1364137.64);

  // Duplicate invoice must throw unless allowRevision is true
  assert.throws(() => {
    store.saveInvoice({
      invoiceNo: 'ZF261121-3',
      customerName: 'CHAMPION',
      grossTotal: 14499050,
      discountPct: 6,
      rebatePct: 14,
      vatPct: 7.5,
      transportation: 500000,
      amountPaid: 11000000,
    });
  }, /DUPLICATE_INVOICE/);

  // Standalone payment reduces CHAMPION debt
  store.recordStandalonePayment({
    customerName: 'CHAMPION',
    amount: 364137.64,
    paymentDate: '2026-11-25',
    reference: 'WEMA-TRF-001',
  });
  assert.equal(store.getCustomerBalance('CHAMPION').currentOwing, 1000000);

  // Per-customer custom rates for KELECHI (e.g. 5% discount, 10% rebate, 7.5% VAT)
  store.upsertCustomer({ name: 'KELECHI', discountPct: 5, rebatePct: 10, vatPct: 7.5 });
  const parsedKel = await parseSupplierWorkbook(kelechiXlsx);
  assert.equal(parsedKel.declaredTotal, 12629030);
  const kelRecord = store.saveInvoice({
    invoiceNo: parsedKel.invoiceNo,
    invoiceDate: parsedKel.invoiceDate,
    customerName: 'KELECHI',
    grossTotal: parsedKel.declaredTotal,
    discountPct: 5,
    rebatePct: 10,
    vatPct: 7.5,
    transportation: 500000,
    amountPaid: 0,
    items: parsedKel.items,
    audit: parsedKel.audit,
  });
  assert.ok(kelRecord.settlement.finalAmount > 0);

  // Option A Excel export preserves file & shifts footer merges cleanly
  const outChamp = path.join(tmpDir, 'CHAMPION_CONTINUED.xlsx');
  await exportContinuedWorkbook({
    sourcePath: championXlsx,
    outputPath: outChamp,
    parsed: parsedChamp,
    settlement: champRecord.settlement,
  });
  const checkWb = new ExcelJS.Workbook();
  await checkWb.xlsx.readFile(outChamp);
  const checkWs = checkWb.worksheets[0];
  assert.ok(checkWs.model.merges.some((m) => m.startsWith('A39:E39') || m.includes('39')), 'Shifted bank merge exists');

  // Google Drive API backup & restore round-trip (requires connected OAuth, no auto-detect)
  const noAuthSync = await performFullBackupSync(store);
  assert.equal(noAuthSync.driveSynced, false);

  store.updateSettings({
    googleDriveAuth: {
      accessToken: 'test-token',
      refreshToken: 'test-refresh',
      expiresAt: Date.now() + 3600_000,
      userEmail: 'auditor@example.com',
    },
  });

  const uploadedFiles = [];
  const mockFetch = async (url, opts = {}) => {
    const u = String(url);
    if (u.includes('vtracking_Backups') && u.includes('vnd.google-apps.folder')) {
      return { ok: true, json: async () => ({ files: [{ id: 'folder-1', name: 'vtracking_Backups' }] }) };
    }
    if (u.includes('in%20parents') && u.includes('application%2Fjson')) {
      return {
        ok: true,
        json: async () => ({
          files: [{ id: 'file-latest', name: 'vtracking_backup_latest.json', modifiedTime: new Date().toISOString() }],
        }),
      };
    }
    if (u.includes('in%20parents')) {
      return { ok: true, json: async () => ({ files: [] }) };
    }
    if (u.includes('upload/drive/v3/files')) {
      const id = `drive-file-${uploadedFiles.length + 1}`;
      uploadedFiles.push({ id, method: opts.method });
      return { ok: true, json: async () => ({ id, name: 'uploaded' }) };
    }
    if (u.includes('?alt=media')) {
      const raw = fs.readFileSync(path.join(store.backupsDir, 'vtracking_backup_latest.json'), 'utf8');
      return { ok: true, json: async () => JSON.parse(raw) };
    }
    throw new Error(`Unexpected fetch: ${u}`);
  };

  const syncRes = await performFullBackupSync(store, { fetchImpl: mockFetch });
  assert.equal(syncRes.driveSynced, true);
  assert.equal(syncRes.verified, true);
  assert.ok(uploadedFiles.length >= 3 && uploadedFiles.length <= 4);

  const cloudList = await listDriveBackups(store, { fetchImpl: mockFetch });
  assert.equal(cloudList.length, 1);

  const freshStore = new LedgerStore(path.join(tmpDir, 'restored_data'));
  freshStore.updateSettings({
    googleDriveAuth: {
      accessToken: 'test-token',
      refreshToken: 'test-refresh',
      expiresAt: Date.now() + 3600_000,
      userEmail: 'auditor@example.com',
    },
  });
  await downloadAndRestoreFromDrive(freshStore, cloudList[0].id, { fetchImpl: mockFetch });
  assert.equal(freshStore.getCustomerBalance('CHAMPION').currentOwing, 1000000);
  assert.equal(freshStore.db.invoices.length, 2);

  // Verify Opening Balance lock after transactions exist
  assert.throws(() => {
    freshStore.upsertCustomer({ name: 'CHAMPION', openingBalance: 50000 });
  }, /Opening balance is locked/);

  // Verify Revision Reason is recorded cleanly
  const revisedChamp = freshStore.saveInvoice({
    invoiceNo: 'ZF261121-3',
    invoiceDate: '11/21/2026',
    customerName: 'CHAMPION',
    grossTotal: 14499050,
    discountPct: 6,
    rebatePct: 14,
    vatPct: 7.5,
    transportation: 550000,
    amountPaid: 11000000,
    allowRevision: true,
    revisionReason: 'Transport updated to 550k',
  });
  assert.equal(revisedChamp.revisions.length, 1);
  assert.equal(revisedChamp.revisions[0].reason, 'Transport updated to 550k');

  // Verify Statement date sorting across MM/DD/YYYY and YYYY-MM-DD (including 2027)
  freshStore.recordStandalonePayment({
    customerName: 'CHAMPION',
    amount: 100000,
    paymentDate: '2027-01-05',
    reference: 'NEW-YEAR-PAY',
  });
  const stmt = freshStore.getCustomerStatement('CHAMPION');
  assert.equal(stmt.transactions[0].ref, 'ZF261121-3');
  assert.equal(stmt.transactions[stmt.transactions.length - 1].ref, 'NEW-YEAR-PAY');

  // Verify allInvoices is NOT capped at 15
  for (let idx = 1; idx <= 18; idx++) {
    freshStore.saveInvoice({
      invoiceNo: `BULK-${idx}`,
      invoiceDate: '12/01/2026',
      customerName: 'KELECHI',
      grossTotal: 100000,
      discountPct: 6,
      rebatePct: 14,
      vatPct: 7.5,
      transportation: 0,
      amountPaid: 0,
    });
  }
  const summary = freshStore.getDashboardSummary();
  assert.equal(summary.recentInvoices.length, 15);
  assert.equal(summary.allInvoices.length, 20);

  fs.rmSync(tmpDir, { recursive: true, force: true });
});
