import fs from 'fs';
import path from 'path';
import { computeSettlement, fromKobo, toKobo } from './billingMath.js';

const DEFAULT_SETTINGS = {
  defaultDiscountPct: 6,
  defaultRebatePct: 14,
  defaultVatPct: 7.5,
  googleOAuthClientId: '',
  googleOAuthClientSecret: '',
  googleDriveAuth: null,
  autoSyncOnSave: true,
};

function createEmptyDb() {
  return {
    version: 1,
    updatedAt: new Date().toISOString(),
    settings: { ...DEFAULT_SETTINGS },
    customers: {},
    invoices: [],
    payments: [],
  };
}

export function normalizeCustomerKey(name) {
  return String(name || '').trim().toUpperCase();
}

export function normalizeInvoiceNo(no) {
  return String(no || '').trim().toUpperCase();
}

export function normalizeSortDate(dateStr) {
  const s = String(dateStr || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const slash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slash) {
    const a = Number(slash[1]);
    const b = Number(slash[2]);
    const yyyy = slash[3];
    // Supplier uses MM/DD/YYYY; if first part > 12, treat as DD/MM/YYYY
    const mm = a > 12 ? b : a;
    const dd = a > 12 ? a : b;
    return `${yyyy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
  }
  return s || '9999-99-99';
}

export class LedgerStore {
  constructor(dataDir) {
    this.dataDir = dataDir;
    this.dbPath = path.join(dataDir, 'vtracking_db.json');
    this.originalsDir = path.join(dataDir, 'Originals');
    this.continuedDir = path.join(dataDir, 'Continued_Invoices');
    this.backupsDir = path.join(dataDir, 'Backups');
    this.ensureDirs();
    this.db = this.load();
  }

  ensureDirs() {
    for (const dir of [this.dataDir, this.originalsDir, this.continuedDir, this.backupsDir]) {
      fs.mkdirSync(dir, { recursive: true });
    }
  }

  load() {
    if (!fs.existsSync(this.dbPath)) {
      const empty = createEmptyDb();
      this._atomicWrite(empty);
      return empty;
    }
    const raw = fs.readFileSync(this.dbPath, 'utf8');
    const parsed = JSON.parse(raw);
    return {
      ...createEmptyDb(),
      ...parsed,
      settings: { ...DEFAULT_SETTINGS, ...(parsed.settings || {}) },
      customers: parsed.customers || {},
      invoices: parsed.invoices || [],
      payments: parsed.payments || [],
    };
  }

  _atomicWrite(data) {
    data.updatedAt = new Date().toISOString();
    const tmpPath = `${this.dbPath}.tmp`;
    fs.writeFileSync(tmpPath, JSON.stringify(data, null, 2), 'utf8');
    fs.renameSync(tmpPath, this.dbPath);
  }

  save() {
    this._atomicWrite(this.db);
  }

  getSettings() {
    return { ...this.db.settings };
  }

  updateSettings(patch) {
    this.db.settings = { ...this.db.settings, ...patch };
    this.save();
    return this.getSettings();
  }

  upsertCustomer({
    name,
    discountPct,
    rebatePct,
    vatPct,
    defaultTransport,
    openingBalance,
    phone,
    address,
    notes,
  }) {
    const key = normalizeCustomerKey(name);
    if (!key) throw new Error('Customer name is required.');
    const existing = this.db.customers[key];
    const s = this.db.settings;

    let finalOpening = existing ? existing.openingBalance : 0;
    if (openingBalance !== undefined && openingBalance !== '') {
      const requestedOpening = fromKobo(toKobo(openingBalance));
      if (existing && toKobo(requestedOpening) !== toKobo(existing.openingBalance || 0)) {
        const bal = this.getCustomerBalance(key);
        if (bal.invoiceCount > 0 || bal.paymentCount > 0) {
          throw new Error('Opening balance is locked after invoices or payments exist. Record a payment or adjustment instead.');
        }
      }
      finalOpening = requestedOpening;
    }

    const record = {
      key,
      name: String(name).trim().toUpperCase(),
      discountPct: discountPct !== undefined && discountPct !== '' ? Number(discountPct) : existing ? existing.discountPct : s.defaultDiscountPct,
      rebatePct: rebatePct !== undefined && rebatePct !== '' ? Number(rebatePct) : existing ? existing.rebatePct : s.defaultRebatePct,
      vatPct: vatPct !== undefined && vatPct !== '' ? Number(vatPct) : existing ? existing.vatPct : s.defaultVatPct,
      defaultTransport: defaultTransport !== undefined && defaultTransport !== '' ? Number(defaultTransport) : existing ? existing.defaultTransport : 0,
      openingBalance: finalOpening,
      phone: phone !== undefined ? String(phone).trim() : existing ? existing.phone : '',
      address: address !== undefined ? String(address).trim() : existing ? existing.address : '',
      notes: notes !== undefined ? String(notes).trim() : existing ? existing.notes : '',
      createdAt: existing ? existing.createdAt : new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };

    this.db.customers[key] = record;
    this.save();
    return record;
  }

  getCustomer(name) {
    const key = normalizeCustomerKey(name);
    return this.db.customers[key] || null;
  }

  /**
   * Computes a customer's current balance owing in exact kobo.
   * Optionally excludes a specific invoiceNo (used when revising an existing invoice).
   */
  getCustomerBalance(name, excludeInvoiceNo = null) {
    const key = normalizeCustomerKey(name);
    const customer = this.db.customers[key];
    const openingKobo = customer ? toKobo(customer.openingBalance || 0) : 0;
    const excludeKey = excludeInvoiceNo ? normalizeInvoiceNo(excludeInvoiceNo) : null;

    let invoicedKobo = 0;
    let invoicePaidKobo = 0;
    let invoiceCount = 0;

    for (const inv of this.db.invoices) {
      if (normalizeCustomerKey(inv.customerName) !== key) continue;
      if (excludeKey && normalizeInvoiceNo(inv.invoiceNo) === excludeKey) continue;
      invoiceCount += 1;
      invoicedKobo += toKobo(inv.settlement.finalAmount);
      invoicePaidKobo += toKobo(inv.settlement.amountPaid);
    }

    let standalonePaidKobo = 0;
    let paymentCount = 0;
    for (const p of this.db.payments) {
      if (normalizeCustomerKey(p.customerName) !== key) continue;
      paymentCount += 1;
      standalonePaidKobo += toKobo(p.amount);
    }

    const totalPaidKobo = invoicePaidKobo + standalonePaidKobo;
    const currentOwingKobo = openingKobo + invoicedKobo - totalPaidKobo;

    return {
      openingBalance: fromKobo(openingKobo),
      totalInvoiced: fromKobo(invoicedKobo),
      totalPaid: fromKobo(totalPaidKobo),
      currentOwing: fromKobo(currentOwingKobo),
      invoiceCount,
      paymentCount,
    };
  }

  listCustomersWithBalances() {
    const list = [];
    for (const key of Object.keys(this.db.customers)) {
      const cust = this.db.customers[key];
      const bal = this.getCustomerBalance(key);
      list.push({ ...cust, ...bal });
    }
    list.sort((a, b) => b.currentOwing - a.currentOwing);
    return list;
  }

  findInvoice(invoiceNo) {
    const target = normalizeInvoiceNo(invoiceNo);
    return this.db.invoices.find((inv) => normalizeInvoiceNo(inv.invoiceNo) === target) || null;
  }

  /**
   * Saves a new invoice or revises an existing one (when allowRevision === true).
   */
  saveInvoice({
    invoiceNo,
    invoiceDate,
    customerName,
    grossTotal,
    discountPct,
    rebatePct,
    vatPct,
    transportation,
    amountPaid,
    paymentDate,
    paymentRef,
    notes,
    items,
    audit,
    originalFileName,
    originalSavedPath,
    continuedSavedPath,
    allowRevision = false,
    revisionReason = '',
  }) {
    const invKey = normalizeInvoiceNo(invoiceNo);
    if (!invKey) throw new Error('Invoice Number is required and must be unique.');

    const existingIdx = this.db.invoices.findIndex((i) => normalizeInvoiceNo(i.invoiceNo) === invKey);
    if (existingIdx !== -1 && !allowRevision) {
      throw new Error(`DUPLICATE_INVOICE:${invKey}`);
    }

    // Ensure customer exists
    let cust = this.getCustomer(customerName);
    if (!cust) {
      cust = this.upsertCustomer({
        name: customerName,
        discountPct,
        rebatePct,
        vatPct,
      });
    }

    // Previous balance excludes this invoice if revising it
    const balBefore = this.getCustomerBalance(cust.name, allowRevision ? invKey : null);
    const settlement = computeSettlement({
      grossTotal,
      discountPct,
      rebatePct,
      vatPct,
      transportation,
      previousBalance: balBefore.currentOwing,
      amountPaid,
    });

    const now = new Date().toISOString();
    if (existingIdx !== -1) {
      const prev = this.db.invoices[existingIdx];
      const revisionSnapshot = {
        revisedAt: now,
        reason: String(revisionReason || '').trim() || 'Invoice revised',
        previousSettlement: prev.settlement,
        previousCustomer: prev.customerName,
      };
      const updated = {
        ...prev,
        invoiceNo: String(invoiceNo).trim().toUpperCase(),
        invoiceDate: invoiceDate || prev.invoiceDate,
        customerName: cust.name,
        settlement,
        paymentDate: paymentDate || '',
        paymentRef: paymentRef || '',
        notes: notes || '',
        items: items || prev.items,
        audit: audit || prev.audit,
        originalFileName: originalFileName || prev.originalFileName,
        originalSavedPath: originalSavedPath || prev.originalSavedPath,
        continuedSavedPath: continuedSavedPath || prev.continuedSavedPath,
        updatedAt: now,
        revisions: [...(prev.revisions || []), revisionSnapshot],
      };
      this.db.invoices[existingIdx] = updated;
      this.save();
      return updated;
    }

    const record = {
      id: `INV-${Date.now()}`,
      invoiceNo: String(invoiceNo).trim().toUpperCase(),
      invoiceDate: invoiceDate || new Date().toISOString().slice(0, 10),
      customerName: cust.name,
      settlement,
      paymentDate: paymentDate || '',
      paymentRef: paymentRef || '',
      notes: notes || '',
      items: items || [],
      audit: audit || { ok: true, errors: [] },
      originalFileName: originalFileName || '',
      originalSavedPath: originalSavedPath || '',
      continuedSavedPath: continuedSavedPath || '',
      createdAt: now,
      updatedAt: now,
      revisions: [],
    };

    this.db.invoices.push(record);
    this.save();
    return record;
  }

  recordStandalonePayment({ customerName, amount, paymentDate, reference, notes }) {
    const cust = this.getCustomer(customerName);
    if (!cust) throw new Error(`Customer "${customerName}" not found.`);
    const amtKobo = toKobo(amount);
    if (amtKobo <= 0) throw new Error('Payment amount must be greater than zero.');

    const record = {
      id: `PAY-${Date.now()}`,
      customerName: cust.name,
      amount: fromKobo(amtKobo),
      paymentDate: paymentDate || new Date().toISOString().slice(0, 10),
      reference: String(reference || '').trim(),
      notes: String(notes || '').trim(),
      createdAt: new Date().toISOString(),
    };
    this.db.payments.push(record);
    this.save();
    return record;
  }

  getCustomerStatement(customerName) {
    const cust = this.getCustomer(customerName);
    if (!cust) throw new Error(`Customer "${customerName}" not found.`);
    const key = cust.key;

    const events = [];
    if (toKobo(cust.openingBalance || 0) !== 0) {
      events.push({
        sortDate: '0000-00-00',
        date: 'Opening',
        ref: 'OPENING',
        description: 'Opening Balance Brought Forward',
        debit: cust.openingBalance > 0 ? cust.openingBalance : 0,
        credit: cust.openingBalance < 0 ? Math.abs(cust.openingBalance) : 0,
      });
    }

    for (const inv of this.db.invoices) {
      if (normalizeCustomerKey(inv.customerName) !== key) continue;
      const rawDate = inv.invoiceDate || inv.createdAt.slice(0, 10);
      events.push({
        sortDate: normalizeSortDate(rawDate),
        date: rawDate,
        ref: inv.invoiceNo,
        description: `Invoice ${inv.invoiceNo} (Gross ${inv.settlement.grossTotal.toLocaleString()})`,
        debit: inv.settlement.finalAmount,
        credit: inv.settlement.amountPaid,
      });
    }

    for (const p of this.db.payments) {
      if (normalizeCustomerKey(p.customerName) !== key) continue;
      const rawDate = p.paymentDate || p.createdAt.slice(0, 10);
      events.push({
        sortDate: normalizeSortDate(rawDate),
        date: rawDate,
        ref: p.reference || p.id,
        description: `Payment Received${p.notes ? ` — ${p.notes}` : ''}`,
        debit: 0,
        credit: p.amount,
      });
    }

    events.sort((a, b) => a.sortDate.localeCompare(b.sortDate));

    let runningKobo = 0;
    const transactions = events.map((ev) => {
      runningKobo += toKobo(ev.debit) - toKobo(ev.credit);
      return { ...ev, runningBalance: fromKobo(runningKobo) };
    });

    return {
      customer: cust,
      balance: this.getCustomerBalance(cust.name),
      transactions,
    };
  }

  getDashboardSummary() {
    const customers = this.listCustomersWithBalances();
    let totalOwingKobo = 0;
    let totalInvoicedKobo = 0;
    let totalPaidKobo = 0;

    for (const c of customers) {
      if (toKobo(c.currentOwing) > 0) totalOwingKobo += toKobo(c.currentOwing);
      totalInvoicedKobo += toKobo(c.totalInvoiced) + toKobo(c.openingBalance);
      totalPaidKobo += toKobo(c.totalPaid);
    }

    const allInvoices = [...this.db.invoices].sort((a, b) =>
      (b.updatedAt || b.createdAt).localeCompare(a.updatedAt || a.createdAt)
    );

    const allPayments = [...this.db.payments].sort((a, b) =>
      b.createdAt.localeCompare(a.createdAt)
    );

    return {
      totalOwing: fromKobo(totalOwingKobo),
      totalInvoiced: fromKobo(totalInvoicedKobo),
      totalCollected: fromKobo(totalPaidKobo),
      customerCount: customers.length,
      invoiceCount: this.db.invoices.length,
      customers,
      allInvoices,
      recentInvoices: allInvoices.slice(0, 15),
      allPayments,
      recentPayments: allPayments.slice(0, 15),
    };
  }

  exportSnapshot() {
    return JSON.parse(JSON.stringify(this.db));
  }

  restoreSnapshot(snapshotObj) {
    if (!snapshotObj || typeof snapshotObj !== 'object' || !snapshotObj.customers || !Array.isArray(snapshotObj.invoices)) {
      throw new Error('Invalid vtracking backup file format.');
    }
    this.db = {
      ...createEmptyDb(),
      ...snapshotObj,
      settings: { ...DEFAULT_SETTINGS, ...(snapshotObj.settings || {}) },
    };
    this.save();
    return this.getDashboardSummary();
  }
}
