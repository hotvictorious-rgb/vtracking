import electronPkg from 'electron';
const { app, BrowserWindow, dialog, ipcMain, shell } = electronPkg;
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { computeSettlement } from '../core/billingMath.js';
import {
  convertXlsxToPdf,
  exportContinuedWorkbook,
  exportCustomerStatementWorkbook,
  parseSupplierWorkbook,
} from '../core/excelProcessor.js';
import {
  downloadAndRestoreFromDrive,
  listDriveBackups,
  performFullBackupSync,
  startGoogleDriveOAuth,
} from '../core/googleDriveSync.js';
import { LedgerStore, normalizeInvoiceNo } from '../core/ledgerStore.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..', '..');
let DATA_DIR = path.join(ROOT_DIR, 'vtracking_data');

let mainWindow;
let store;

async function renderHtmlToPdfFallback(html, outPdfPath) {
  const win = new BrowserWindow({
    show: false,
    webPreferences: { offscreen: true, contextIsolation: true },
  });
  try {
    await win.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(html)}`);
    const pdfBuf = await win.webContents.printToPDF({
      pageSize: 'A4',
      printBackground: true,
      margins: { top: 0.4, bottom: 0.4, left: 0.4, right: 0.4 },
    });
    fs.writeFileSync(outPdfPath, pdfBuf);
    return outPdfPath;
  } finally {
    win.destroy();
  }
}

function buildFallbackInvoiceHtml({ parsed, settlement, invoiceNo, invoiceDate, customerName, paymentNote }) {
  const fmt = (n) => '₦' + Number(n || 0).toLocaleString('en-NG', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const rows = (parsed.items || [])
    .map(
      (it) => `<tr><td>${it.sn}</td><td>${it.product}</td><td>${it.densityColor}</td><td>${it.size}</td><td style="text-align:right">${fmt(it.price)}</td><td style="text-align:center">${it.qty}</td><td style="text-align:right">${fmt(it.amount)}</td><td style="text-align:center">${Math.round((it.discRate ?? 1) * 100)}%</td><td style="text-align:right">${fmt(it.amountAfterDisc)}</td></tr>`
    )
    .join('');
  return `<!DOCTYPE html><html><body style="font-family:Segoe UI,sans-serif;font-size:11px;color:#0f172a">
    <h2 style="text-align:center;margin:0">Top Qualitee — ZHENG FA INDUSTRY FZE</h2>
    <p style="margin:6px 0"><strong>INVOICE NO:</strong> ${invoiceNo} | <strong>Date:</strong> ${invoiceDate} | <strong>Customer:</strong> ${customerName}</p>
    <table style="width:100%;border-collapse:collapse;margin-top:8px" border="1" cellpadding="4">
      <thead><tr><th>S/N</th><th>Product</th><th>Density/Color</th><th>SIZE</th><th>Price</th><th>QTY</th><th>Amount</th><th>DISC</th><th>After Disc</th></tr></thead>
      <tbody>${rows}</tbody>
    </table>
    <table style="width:55%;margin-left:auto;margin-top:12px;border-collapse:collapse" border="1" cellpadding="4">
      <tr><td>Gross Total</td><td style="text-align:right">${fmt(settlement.grossTotal)}</td></tr>
      <tr><td>Discount (${settlement.discountPct}%)</td><td style="text-align:right">${fmt(settlement.discountAmount)}</td></tr>
      <tr><td>Bal after Discount</td><td style="text-align:right"><strong>${fmt(settlement.afterDiscount)}</strong></td></tr>
      <tr><td>Rebate (${settlement.rebatePct}% after Disc)</td><td style="text-align:right">${fmt(settlement.rebateAmount)}</td></tr>
      <tr><td>Bal after Rebate</td><td style="text-align:right"><strong>${fmt(settlement.afterRebate)}</strong></td></tr>
      <tr><td>VAT (${settlement.vatPct}% on Rebate)</td><td style="text-align:right">${fmt(settlement.vatAmount)}</td></tr>
      <tr><td>Bal after VAT</td><td style="text-align:right"><strong>${fmt(settlement.afterVat)}</strong></td></tr>
      <tr><td>Transportation</td><td style="text-align:right">${fmt(settlement.transportation)}</td></tr>
      <tr style="background:#dbeafe"><td><strong>FINAL AMOUNT</strong></td><td style="text-align:right"><strong>${fmt(settlement.finalAmount)}</strong></td></tr>
      <tr><td>Previous Balance Owing</td><td style="text-align:right">${fmt(settlement.previousBalance)}</td></tr>
      <tr><td>Total Payable</td><td style="text-align:right"><strong>${fmt(settlement.totalPayable)}</strong></td></tr>
      <tr><td>Amount Paid ${paymentNote ? `(${paymentNote})` : ''}</td><td style="text-align:right">${fmt(settlement.amountPaid)}</td></tr>
      <tr style="background:#fef3c7"><td><strong>CURRENT BALANCE OWING</strong></td><td style="text-align:right"><strong>${fmt(settlement.currentBalance)}</strong></td></tr>
    </table>
  </body></html>`;
}

async function generatePdfWithFallback(xlsxPath, fallbackHtml = '') {
  try {
    const loPdf = await convertXlsxToPdf(xlsxPath);
    if (loPdf) return loPdf;
  } catch {}
  if (!fallbackHtml) return null;
  const pdfPath = xlsxPath.replace(/\.xlsx$/i, '.pdf');
  return await renderHtmlToPdfFallback(fallbackHtml, pdfPath);
}

async function maybeAutoSync() {
  const settings = store.getSettings();
  if (settings.autoSyncOnSave) {
    try {
      return await performFullBackupSync(store);
    } catch (err) {
      return { driveSynced: false, error: err.message };
    }
  }
  return null;
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1340,
    height: 860,
    minWidth: 1080,
    minHeight: 700,
    title: 'vtracking — Invoice Audit & Customer Debt Manager',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  mainWindow.setMenuBarVisibility(false);
  mainWindow.loadFile(path.join(ROOT_DIR, 'src', 'renderer', 'index.html'));
}

app.whenReady().then(() => {
  if (app.isPackaged) {
    DATA_DIR = path.join(app.getPath('userData'), 'vtracking_data');
  }
  store = new LedgerStore(DATA_DIR);
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

// =========================================================================
// IPC HANDLERS
// =========================================================================

ipcMain.handle('get-dashboard', () => {
  return {
    ...store.getDashboardSummary(),
    settings: store.getSettings(),
    dataDir: DATA_DIR,
  };
});

ipcMain.handle('pick-excel-file', async () => {
  const res = await dialog.showOpenDialog(mainWindow, {
    title: 'Select Supplier Excel Invoice (.xlsx)',
    filters: [{ name: 'Excel Spreadsheets', extensions: ['xlsx'] }],
    properties: ['openFile'],
  });
  if (res.canceled || res.filePaths.length === 0) return null;
  return res.filePaths[0];
});

ipcMain.handle('parse-excel-file', async (_evt, filePath) => {
  const parsed = await parseSupplierWorkbook(filePath);
  const existing = parsed.invoiceNo ? store.findInvoice(parsed.invoiceNo) : null;
  const cust = parsed.consignee ? store.getCustomer(parsed.consignee) : null;
  const s = store.getSettings();
  const bal = parsed.consignee
    ? store.getCustomerBalance(parsed.consignee, existing ? parsed.invoiceNo : null)
    : { currentOwing: 0 };

  return {
    filePath,
    fileName: path.basename(filePath),
    parsed,
    duplicateInvoice: existing
      ? {
          invoiceNo: existing.invoiceNo,
          customerName: existing.customerName,
          finalAmount: existing.settlement.finalAmount,
          updatedAt: existing.updatedAt,
        }
      : null,
    customerConfig: cust || {
      name: parsed.consignee || '',
      discountPct: s.defaultDiscountPct,
      rebatePct: s.defaultRebatePct,
      vatPct: s.defaultVatPct,
      defaultTransport: 0,
      isNew: true,
    },
    previousBalance: bal.currentOwing,
  };
});

ipcMain.handle('preview-settlement', (_evt, payload) => {
  const { customerName, excludeInvoiceNo, ...calcInputs } = payload;
  let prevBal = Number(calcInputs.previousBalance || 0);
  if (customerName) {
    const bal = store.getCustomerBalance(customerName, excludeInvoiceNo || null);
    prevBal = bal.currentOwing;
  }
  return computeSettlement({ ...calcInputs, previousBalance: prevBal });
});

ipcMain.handle('save-and-export-invoice', async (_evt, payload) => {
  const {
    sourceFilePath,
    parsed,
    invoiceNo,
    invoiceDate,
    customerName,
    discountPct,
    rebatePct,
    vatPct,
    transportation,
    amountPaid,
    paymentDate,
    paymentRef,
    notes,
    allowRevision,
    revisionReason,
    useComputedGross,
  } = payload;

  const invClean = normalizeInvoiceNo(invoiceNo).replace(/[\\/:*?"<>|]/g, '_');
  const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);

  // Archive untouched original
  const originalDest = path.join(store.originalsDir, `${invClean}_${stamp}_ORIGINAL.xlsx`);
  fs.copyFileSync(sourceFilePath, originalDest);

  const selectedGrossTotal =
    useComputedGross && parsed.audit ? parsed.audit.computedGrossTotal : parsed.declaredTotal;

  // Save to ledger first (enforces uniqueness + computes exact kobo settlement)
  const record = store.saveInvoice({
    invoiceNo,
    invoiceDate,
    customerName,
    grossTotal: selectedGrossTotal,
    discountPct,
    rebatePct,
    vatPct,
    transportation,
    amountPaid,
    paymentDate,
    paymentRef,
    notes,
    items: parsed.items,
    audit: parsed.audit,
    originalFileName: path.basename(sourceFilePath),
    originalSavedPath: originalDest,
    continuedSavedPath: '',
    allowRevision: !!allowRevision,
    revisionReason: revisionReason || '',
  });

  // Export Option A continued Excel + PDF copy (LibreOffice or built-in Electron PDF fallback)
  let continuedDest = path.join(store.continuedDir, `${invClean}_${record.customerName}_CONTINUED.xlsx`);
  try {
    await exportContinuedWorkbook({
      sourcePath: sourceFilePath,
      outputPath: continuedDest,
      parsed,
      settlement: record.settlement,
      consigneeOverride: record.customerName,
      invoiceNoOverride: record.invoiceNo,
      paymentNote: paymentRef || paymentDate || '',
    });
  } catch {
    continuedDest = path.join(store.continuedDir, `${invClean}_${record.customerName}_${stamp}_CONTINUED.xlsx`);
    await exportContinuedWorkbook({
      sourcePath: sourceFilePath,
      outputPath: continuedDest,
      parsed,
      settlement: record.settlement,
      consigneeOverride: record.customerName,
      invoiceNoOverride: record.invoiceNo,
      paymentNote: paymentRef || paymentDate || '',
    });
  }

  const fallbackHtml = buildFallbackInvoiceHtml({
    parsed,
    settlement: record.settlement,
    invoiceNo: record.invoiceNo,
    invoiceDate: record.invoiceDate,
    customerName: record.customerName,
    paymentNote: paymentRef || paymentDate || '',
  });
  const pdfPath = await generatePdfWithFallback(continuedDest, fallbackHtml);

  // Update path on record
  record.continuedSavedPath = continuedDest;
  record.continuedPdfPath = pdfPath || '';
  store.save();

  const syncResult = await maybeAutoSync();

  return {
    record,
    continuedPath: continuedDest,
    pdfPath,
    originalPath: originalDest,
    syncResult,
  };
});

async function regenerateContinuedXlsx(inv) {
  let targetXlsx = inv.continuedSavedPath;
  if (inv.originalSavedPath && fs.existsSync(inv.originalSavedPath)) {
    const parsed = await parseSupplierWorkbook(inv.originalSavedPath);
    try {
      await exportContinuedWorkbook({
        sourcePath: inv.originalSavedPath,
        outputPath: targetXlsx,
        parsed,
        settlement: inv.settlement,
        consigneeOverride: inv.customerName,
        invoiceNoOverride: inv.invoiceNo,
        paymentNote: inv.paymentRef || inv.paymentDate || '',
      });
    } catch {
      const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
      targetXlsx = targetXlsx.replace(/\.xlsx$/i, `_${stamp}.xlsx`);
      await exportContinuedWorkbook({
        sourcePath: inv.originalSavedPath,
        outputPath: targetXlsx,
        parsed,
        settlement: inv.settlement,
        consigneeOverride: inv.customerName,
        invoiceNoOverride: inv.invoiceNo,
        paymentNote: inv.paymentRef || inv.paymentDate || '',
      });
    }
  }
  return targetXlsx;
}

ipcMain.handle('re-export-invoice', async (_evt, invoiceNo) => {
  const inv = store.findInvoice(invoiceNo);
  if (!inv) throw new Error(`Invoice ${invoiceNo} not found.`);
  const targetXlsx = await regenerateContinuedXlsx(inv);
  if (targetXlsx && fs.existsSync(targetXlsx)) {
    await shell.openPath(targetXlsx);
    return targetXlsx;
  }
  throw new Error('Exported Excel file not found on disk.');
});

ipcMain.handle('re-export-invoice-pdf', async (_evt, invoiceNo) => {
  const inv = store.findInvoice(invoiceNo);
  if (!inv) throw new Error(`Invoice ${invoiceNo} not found.`);
  const targetXlsx = await regenerateContinuedXlsx(inv);
  if (targetXlsx && fs.existsSync(targetXlsx)) {
    const fallbackHtml = buildFallbackInvoiceHtml({
      parsed: { items: inv.items || [] },
      settlement: inv.settlement,
      invoiceNo: inv.invoiceNo,
      invoiceDate: inv.invoiceDate,
      customerName: inv.customerName,
      paymentNote: inv.paymentRef || inv.paymentDate || '',
    });
    const pdfPath = await generatePdfWithFallback(targetXlsx, fallbackHtml);
    if (!pdfPath) throw new Error('Unable to generate PDF.');
    inv.continuedPdfPath = pdfPath;
    store.save();
    await shell.openPath(pdfPath);
    return pdfPath;
  }
  throw new Error('Exported Excel file not found on disk.');
});

ipcMain.handle('get-customer', (_evt, name) => {
  const cust = store.getCustomer(name);
  const s = store.getSettings();
  const bal = store.getCustomerBalance(name);
  return {
    customer: cust || {
      name: String(name || '').trim().toUpperCase(),
      discountPct: s.defaultDiscountPct,
      rebatePct: s.defaultRebatePct,
      vatPct: s.defaultVatPct,
      defaultTransport: 0,
      openingBalance: 0,
      isNew: true,
    },
    balance: bal,
  };
});

ipcMain.handle('upsert-customer', async (_evt, payload) => {
  const cust = store.upsertCustomer(payload);
  const syncResult = await maybeAutoSync();
  return { customer: cust, syncResult };
});

ipcMain.handle('get-customer-statement', (_evt, name) => {
  return store.getCustomerStatement(name);
});

ipcMain.handle('export-customer-statement', async (_evt, payload) => {
  const name = typeof payload === 'string' ? payload : payload.name;
  const format = typeof payload === 'string' ? 'xlsx' : payload.format || 'xlsx';
  const statement = store.getCustomerStatement(name);
  const safeName = statement.customer.name.replace(/[\\/:*?"<>|]/g, '_');
  const outXlsx = path.join(store.backupsDir, `Statement_${safeName}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  await exportCustomerStatementWorkbook({
    customer: statement.customer,
    transactions: statement.transactions,
    outputPath: outXlsx,
  });
  if (format === 'pdf') {
    const fmt = (n) => '₦' + Number(n || 0).toLocaleString('en-NG', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const rows = statement.transactions
      .map((tx) => `<tr><td>${tx.date}</td><td>${tx.ref}</td><td>${tx.description}</td><td style="text-align:right">${tx.debit ? fmt(tx.debit) : '-'}</td><td style="text-align:right">${tx.credit ? fmt(tx.credit) : '-'}</td><td style="text-align:right"><strong>${fmt(tx.runningBalance)}</strong></td></tr>`)
      .join('');
    const html = `<!DOCTYPE html><html><body style="font-family:Segoe UI,sans-serif;font-size:11px"><h2>STATEMENT OF ACCOUNT — ${statement.customer.name}</h2><table style="width:100%;border-collapse:collapse" border="1" cellpadding="5"><thead><tr><th>Date</th><th>Ref</th><th>Description</th><th>Debit</th><th>Credit</th><th>Balance</th></tr></thead><tbody>${rows}</tbody></table></body></html>`;
    const outPdf = await generatePdfWithFallback(outXlsx, html);
    if (!outPdf) throw new Error('Unable to export Statement PDF.');
    await shell.openPath(outPdf);
    return outPdf;
  }
  await shell.openPath(outXlsx);
  return outXlsx;
});

ipcMain.handle('export-master-ledger', async (_evt, format = 'xlsx') => {
  const res = await performFullBackupSync(store);
  if (format === 'pdf') {
    let pdfPath = res.localMasterPdf;
    if (!pdfPath || !fs.existsSync(pdfPath)) {
      const summary = store.getDashboardSummary();
      const fmt = (n) => '₦' + Number(n || 0).toLocaleString('en-NG', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      const rows = summary.customers
        .map((c) => `<tr><td>${c.name}</td><td style="text-align:right">${fmt(c.openingBalance)}</td><td style="text-align:right">${fmt(c.totalInvoiced)}</td><td style="text-align:right">${fmt(c.totalPaid)}</td><td style="text-align:right"><strong>${fmt(c.currentOwing)}</strong></td></tr>`)
        .join('');
      const html = `<!DOCTYPE html><html><body style="font-family:Segoe UI,sans-serif;font-size:11px"><h2>vtracking Master Customer Debt Ledger</h2><table style="width:100%;border-collapse:collapse" border="1" cellpadding="5"><thead><tr><th>Customer</th><th>Opening</th><th>Invoiced</th><th>Paid</th><th>Current Owing</th></tr></thead><tbody>${rows}</tbody></table></body></html>`;
      pdfPath = await generatePdfWithFallback(res.localMasterXlsx, html);
    }
    if (!pdfPath) throw new Error('Unable to export Master Ledger PDF.');
    await shell.openPath(pdfPath);
    return pdfPath;
  }
  await shell.openPath(res.localMasterXlsx);
  return res.localMasterXlsx;
});

ipcMain.handle('record-payment', async (_evt, payload) => {
  const payment = store.recordStandalonePayment(payload);
  const syncResult = await maybeAutoSync();
  return { payment, syncResult };
});

ipcMain.handle('get-settings', () => store.getSettings());

ipcMain.handle('update-settings', async (_evt, patch) => {
  const settings = store.updateSettings(patch);
  return settings;
});

ipcMain.handle('connect-google-drive', async (_evt, { clientId, clientSecret }) => {
  store.updateSettings({
    googleOAuthClientId: String(clientId || '').trim(),
    googleOAuthClientSecret: String(clientSecret || '').trim(),
  });
  const auth = await startGoogleDriveOAuth({
    clientId,
    clientSecret,
    openExternalFn: (url) => shell.openExternal(url),
  });
  store.updateSettings({ googleDriveAuth: auth });
  return auth;
});

ipcMain.handle('disconnect-google-drive', () => {
  store.updateSettings({ googleDriveAuth: null });
  return true;
});

ipcMain.handle('list-drive-backups', async () => {
  return await listDriveBackups(store);
});

ipcMain.handle('restore-drive-backup', async (_evt, fileId) => {
  return await downloadAndRestoreFromDrive(store, fileId);
});

ipcMain.handle('sync-backup-now', async () => {
  return await performFullBackupSync(store);
});

ipcMain.handle('restore-backup-file', async () => {
  const res = await dialog.showOpenDialog(mainWindow, {
    title: 'Select vtracking Backup File (.json) to Restore',
    filters: [{ name: 'vtracking Backup JSON', extensions: ['json'] }],
    properties: ['openFile'],
  });
  if (res.canceled || res.filePaths.length === 0) return null;
  const raw = fs.readFileSync(res.filePaths[0], 'utf8');
  const parsed = JSON.parse(raw);
  return store.restoreSnapshot(parsed);
});

ipcMain.handle('open-path', async (_evt, targetPath) => {
  if (!targetPath || !fs.existsSync(targetPath)) {
    throw new Error(`Path does not exist: ${targetPath}`);
  }
  await shell.openPath(targetPath);
  return true;
});
