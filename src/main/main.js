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
  } = payload;

  const invClean = normalizeInvoiceNo(invoiceNo).replace(/[\\/:*?"<>|]/g, '_');
  const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);

  // Archive untouched original
  const originalDest = path.join(store.originalsDir, `${invClean}_${stamp}_ORIGINAL.xlsx`);
  fs.copyFileSync(sourceFilePath, originalDest);

  // Save to ledger first (enforces uniqueness + computes exact kobo settlement)
  const record = store.saveInvoice({
    invoiceNo,
    invoiceDate,
    customerName,
    grossTotal: parsed.declaredTotal,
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
  });

  // Export Option A continued Excel + PDF copy
  const continuedDest = path.join(store.continuedDir, `${invClean}_${record.customerName}_CONTINUED.xlsx`);
  await exportContinuedWorkbook({
    sourcePath: sourceFilePath,
    outputPath: continuedDest,
    parsed,
    settlement: record.settlement,
    consigneeOverride: record.customerName,
    invoiceNoOverride: record.invoiceNo,
    paymentNote: paymentRef || paymentDate || '',
  });

  let pdfPath = null;
  try {
    pdfPath = await convertXlsxToPdf(continuedDest);
  } catch {
    pdfPath = null;
  }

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

ipcMain.handle('re-export-invoice', async (_evt, invoiceNo) => {
  const inv = store.findInvoice(invoiceNo);
  if (!inv) throw new Error(`Invoice ${invoiceNo} not found.`);
  if (inv.continuedSavedPath && fs.existsSync(inv.continuedSavedPath)) {
    await shell.openPath(inv.continuedSavedPath);
    return inv.continuedSavedPath;
  }
  throw new Error('Exported Excel file not found on disk.');
});

ipcMain.handle('re-export-invoice-pdf', async (_evt, invoiceNo) => {
  const inv = store.findInvoice(invoiceNo);
  if (!inv) throw new Error(`Invoice ${invoiceNo} not found.`);

  // Regenerate from originalSavedPath when available so PDF always reflects latest layout
  let targetXlsx = inv.continuedSavedPath;
  if (inv.originalSavedPath && fs.existsSync(inv.originalSavedPath)) {
    try {
      const parsed = await parseSupplierWorkbook(inv.originalSavedPath);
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
      // If targetXlsx is locked open in LibreOffice, export to a fresh timestamped copy
      const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
      targetXlsx = targetXlsx.replace(/\.xlsx$/i, `_${stamp}.xlsx`);
      const parsed = await parseSupplierWorkbook(inv.originalSavedPath);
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

  if (targetXlsx && fs.existsSync(targetXlsx)) {
    const pdfPath = await convertXlsxToPdf(targetXlsx);
    if (!pdfPath) throw new Error('LibreOffice is required on this PC to convert .xlsx to PDF.');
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
    const outPdf = await convertXlsxToPdf(outXlsx);
    if (!outPdf) throw new Error('LibreOffice is required on this PC to export PDF.');
    await shell.openPath(outPdf);
    return outPdf;
  }
  await shell.openPath(outXlsx);
  return outXlsx;
});

ipcMain.handle('export-master-ledger', async (_evt, format = 'xlsx') => {
  const res = await performFullBackupSync(store);
  if (format === 'pdf') {
    if (!res.localMasterPdf || !fs.existsSync(res.localMasterPdf)) {
      throw new Error('LibreOffice is required on this PC to export Master Ledger PDF.');
    }
    await shell.openPath(res.localMasterPdf);
    return res.localMasterPdf;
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
