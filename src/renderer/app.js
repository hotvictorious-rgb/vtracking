const api = window.vtrackingApi;

let appState = {
  dashboard: null,
  loadedInvoice: null,
  selectedCustomerForStatement: null,
};

const fmt = (n) =>
  '₦' +
  Number(n || 0).toLocaleString('en-NG', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.remove('hidden');
  setTimeout(() => el.classList.add('hidden'), 3200);
}

function switchView(viewName) {
  document.querySelectorAll('.nav-item').forEach((b) => {
    b.classList.toggle('active', b.dataset.view === viewName);
  });
  document.querySelectorAll('.view').forEach((v) => {
    v.classList.toggle('active', v.id === `view-${viewName}`);
  });
}

async function refreshDashboard() {
  const data = await api.getDashboard();
  appState.dashboard = data;

  document.getElementById('kpiTotalOwing').textContent = fmt(data.totalOwing);
  document.getElementById('kpiTotalInvoiced').textContent = fmt(data.totalInvoiced);
  document.getElementById('kpiTotalCollected').textContent = fmt(data.totalCollected);
  document.getElementById('kpiCounts').textContent = `${data.customerCount} / ${data.invoiceCount}`;

  // Drive pill & connection UI
  const pill = document.getElementById('drivePill');
  const pillText = document.getElementById('drivePillText');
  const connBadge = document.getElementById('driveConnBadge');
  const disconnectBtn = document.getElementById('disconnectDriveBtn');
  const auth = data.settings.googleDriveAuth;

  if (auth && auth.accessToken) {
    pill.classList.remove('offline');
    pillText.textContent = auth.userEmail ? `Drive: ${auth.userEmail}` : 'Google Drive Connected';
    connBadge.className = 'badge cleared';
    connBadge.textContent = auth.userEmail ? `CONNECTED (${auth.userEmail})` : 'CONNECTED';
    disconnectBtn.classList.remove('hidden');
  } else {
    pill.classList.add('offline');
    pillText.textContent = 'Drive Not Connected';
    connBadge.className = 'badge owing';
    connBadge.textContent = 'NOT CONNECTED';
    disconnectBtn.classList.add('hidden');
  }

  // Backup settings UI
  document.getElementById('oauthClientIdInput').value = data.settings.googleOAuthClientId || '';
  document.getElementById('oauthClientSecretInput').value = data.settings.googleOAuthClientSecret || '';
  document.getElementById('autoSyncChk').checked = !!data.settings.autoSyncOnSave;
  document.getElementById('localDataDirLbl').textContent = data.dataDir || '';
  document.getElementById('gDefDisc').value = data.settings.defaultDiscountPct ?? 6;
  document.getElementById('gDefRebate').value = data.settings.defaultRebatePct ?? 14;
  document.getElementById('gDefVat').value = data.settings.defaultVatPct ?? 7.5;

  // Datalist & Payment customer select
  const dl = document.getElementById('customerDatalist');
  const paySel = document.getElementById('mPayCustomer');
  dl.innerHTML = '';
  paySel.innerHTML = '';
  for (const c of data.customers) {
    const opt = document.createElement('option');
    opt.value = c.name;
    dl.appendChild(opt);

    const opt2 = document.createElement('option');
    opt2.value = c.name;
    opt2.textContent = `${c.name} (Owing: ${fmt(c.currentOwing)})`;
    paySel.appendChild(opt2);
  }

  // Dashboard Debtors
  const debtorsBody = document.getElementById('dashDebtorsBody');
  debtorsBody.innerHTML = data.customers.length
    ? data.customers
        .map((c) => {
          const st = c.currentOwing > 0.01 ? 'owing' : c.currentOwing < -0.01 ? 'credit' : 'cleared';
          const lbl = st.toUpperCase();
          return `<tr>
            <td><a href="#" class="cust-link" data-cust="${c.name}"><strong>${c.name}</strong></a></td>
            <td>${c.discountPct}% / ${c.rebatePct}% / ${c.vatPct}%</td>
            <td class="num"><strong>${fmt(c.currentOwing)}</strong></td>
            <td><span class="badge ${st}">${lbl}</span></td>
          </tr>`;
        })
        .join('')
    : '<tr><td colspan="4" class="muted">No customers yet. Process an invoice or add a customer.</td></tr>';

  // Dashboard Recent Invoices
  const dashInvBody = document.getElementById('dashInvoicesBody');
  dashInvBody.innerHTML = data.recentInvoices.length
    ? data.recentInvoices
        .slice(0, 8)
        .map(
          (i) => `<tr>
            <td><strong>${i.invoiceNo}</strong></td>
            <td>${i.customerName}</td>
            <td class="num">${fmt(i.settlement.finalAmount)}</td>
            <td class="num">${fmt(i.settlement.amountPaid)}</td>
          </tr>`
        )
        .join('')
    : '<tr><td colspan="4" class="muted">No invoices processed yet.</td></tr>';

  // Customers Table
  const custBody = document.getElementById('customersTableBody');
  custBody.innerHTML = data.customers.length
    ? data.customers
        .map(
          (c) => `<tr>
            <td><strong>${c.name}</strong></td>
            <td class="num">${c.discountPct}%</td>
            <td class="num">${c.rebatePct}%</td>
            <td class="num">${c.vatPct}%</td>
            <td class="num">${fmt(c.openingBalance)}</td>
            <td class="num">${fmt(c.totalInvoiced)}</td>
            <td class="num">${fmt(c.totalPaid)}</td>
            <td class="num"><strong>${fmt(c.currentOwing)}</strong></td>
            <td>
              <button class="btn btn-sm btn-secondary view-stmt-btn" data-cust="${c.name}">Statement</button>
              <button class="btn btn-sm btn-secondary edit-cust-btn" data-cust="${c.name}">Edit</button>
            </td>
          </tr>`
        )
        .join('')
    : '<tr><td colspan="9" class="muted">No customers recorded yet.</td></tr>';

  renderAllInvoicesTable();
}

function renderAllInvoicesTable() {
  if (!appState.dashboard) return;
  const q = (document.getElementById('invoiceSearchInput').value || '').trim().toUpperCase();
  const sourceInvoices = appState.dashboard.allInvoices || appState.dashboard.recentInvoices || [];
  const list = sourceInvoices.filter(
    (i) => !q || i.invoiceNo.toUpperCase().includes(q) || i.customerName.toUpperCase().includes(q)
  );
  const body = document.getElementById('allInvoicesBody');
  body.innerHTML = list.length
    ? list
        .map(
          (i) => `<tr>
            <td><strong>${i.invoiceNo}</strong></td>
            <td>${i.invoiceDate || ''}</td>
            <td>${i.customerName}</td>
            <td class="num">${fmt(i.settlement.grossTotal)}</td>
            <td class="num"><strong>${fmt(i.settlement.finalAmount)}</strong></td>
            <td class="num">${fmt(i.settlement.amountPaid)}</td>
            <td>${i.audit && i.audit.ok ? '<span class="badge cleared">CLEAN</span>' : '<span class="badge owing">ERRORS</span>'}</td>
            <td>
              ${i.revisions && i.revisions.length ? `<button class="btn btn-sm btn-secondary view-revs-btn" data-inv="${i.invoiceNo}">${i.revisions.length} rev</button>` : '0'}
            </td>
            <td>
              <button class="btn btn-sm btn-primary open-inv-xlsx-btn" data-inv="${i.invoiceNo}">Excel</button>
              <button class="btn btn-sm btn-secondary open-inv-pdf-btn" data-inv="${i.invoiceNo}">PDF</button>
            </td>
          </tr>`
        )
        .join('')
    : '<tr><td colspan="9" class="muted">No matching invoices found.</td></tr>';

  const paySource = appState.dashboard.allPayments || appState.dashboard.recentPayments || [];
  const payFiltered = paySource.filter(
    (p) => !q || p.customerName.toUpperCase().includes(q) || (p.reference || '').toUpperCase().includes(q)
  );
  const payBody = document.getElementById('allPaymentsBody');
  payBody.innerHTML = payFiltered.length
    ? payFiltered
        .map(
          (p) => `<tr>
            <td>${p.paymentDate || ''}</td>
            <td><strong>${p.customerName}</strong></td>
            <td class="num"><strong>${fmt(p.amount)}</strong></td>
            <td>${p.reference || '-'}</td>
            <td>${p.notes || '-'}</td>
          </tr>`
        )
        .join('')
    : '<tr><td colspan="5" class="muted">No standalone payments recorded yet.</td></tr>';
}

async function handleExcelSelected(filePath) {
  try {
    const res = await api.parseExcelFile(filePath);
    appState.loadedInvoice = res;

    document.getElementById('processWorkspace').classList.remove('hidden');
    document.getElementById('exportResultBox').classList.add('hidden');
    document.getElementById('loadedFileBadge').textContent = res.fileName;

    // Audit banner
    const ab = document.getElementById('auditBanner');
    if (res.parsed.audit.ok) {
      ab.className = 'banner ok';
      ab.innerHTML = `<strong>✓ Math Audit Passed:</strong> All ${res.parsed.items.length} line items, quantities (${res.parsed.audit.computedQty}), and totals (${fmt(res.parsed.declaredTotal)}) verified cleanly.`;
    } else {
      ab.className = 'banner err';
      ab.innerHTML = `
        <strong>⚠ Math Errors Detected in Supplier Excel:</strong>
        <ul>${res.parsed.audit.errors.map((e) => `<li>${e}</li>`).join('')}</ul>
        <label class="checkbox-inline" style="margin-top:8px;">
          <input type="checkbox" id="useComputedGrossChk" />
          <span>Use Audited Computed Gross Total (<strong>${fmt(res.parsed.audit.computedGrossTotal)}</strong>) instead of Supplier TOTAL (${fmt(res.parsed.declaredTotal)})</span>
        </label>
      `;
      document.getElementById('useComputedGrossChk').addEventListener('change', updateSettlementPreview);
    }

    // Duplicate banner
    const dupBanner = document.getElementById('duplicateBanner');
    const allowChk = document.getElementById('allowRevisionChk');
    allowChk.checked = false;
    document.getElementById('pRevisionReason').value = '';
    if (res.duplicateInvoice) {
      dupBanner.classList.remove('hidden');
      document.getElementById('duplicateText').textContent = `${res.duplicateInvoice.invoiceNo} was already saved for ${res.duplicateInvoice.customerName} (${fmt(res.duplicateInvoice.finalAmount)}).`;
    } else {
      dupBanner.classList.add('hidden');
    }

    // Populate fields
    document.getElementById('pInvoiceNo').value = res.parsed.invoiceNo || '';
    document.getElementById('pInvoiceDate').value = res.parsed.invoiceDate || '';
    document.getElementById('pCustomerName').value = res.parsed.consignee || '';
    document.getElementById('pDiscountPct').value = res.customerConfig.discountPct;
    document.getElementById('pRebatePct').value = res.customerConfig.rebatePct;
    document.getElementById('pVatPct').value = res.customerConfig.vatPct;
    document.getElementById('pTransport').value = res.customerConfig.defaultTransport || 0;
    document.getElementById('pAmountPaid').value = res.parsed.declaredReceived || 0;
    document.getElementById('pPaymentDate').value = res.parsed.invoiceDate || '';
    document.getElementById('pPaymentRef').value = '';

    // Items table
    document.getElementById('itemCountLbl').textContent = res.parsed.items.length;
    document.getElementById('parsedItemsBody').innerHTML = res.parsed.items
      .map(
        (it) => `<tr>
          <td>${it.sn}</td>
          <td>${it.product}</td>
          <td>${it.densityColor}</td>
          <td>${it.size}</td>
          <td class="num">${fmt(it.price)}</td>
          <td class="num">${it.qty}</td>
          <td class="num">${fmt(it.amount)}</td>
          <td class="num">${Math.round((it.discRate ?? 1) * 100)}%</td>
          <td class="num"><strong>${fmt(it.amountAfterDisc)}</strong></td>
        </tr>`
      )
      .join('');

    await updateSettlementPreview();
  } catch (err) {
    alert(`Failed to parse Excel: ${err.message}`);
  }
}

async function updateSettlementPreview() {
  if (!appState.loadedInvoice) return;
  const allowRev = document.getElementById('allowRevisionChk').checked;
  const invNo = document.getElementById('pInvoiceNo').value.trim();
  const custName = document.getElementById('pCustomerName').value.trim();
  const useComputed = document.getElementById('useComputedGrossChk')?.checked || false;
  const gross = useComputed
    ? appState.loadedInvoice.parsed.audit.computedGrossTotal
    : appState.loadedInvoice.parsed.declaredTotal;

  const s = await api.previewSettlement({
    customerName: custName,
    excludeInvoiceNo: allowRev ? invNo : null,
    grossTotal: gross,
    discountPct: Number(document.getElementById('pDiscountPct').value || 0),
    rebatePct: Number(document.getElementById('pRebatePct').value || 0),
    vatPct: Number(document.getElementById('pVatPct').value || 0),
    transportation: Number(document.getElementById('pTransport').value || 0),
    amountPaid: Number(document.getElementById('pAmountPaid').value || 0),
  });

  const owingClass = s.currentBalance > 0.01 ? 'owing' : 'cleared';
  document.getElementById('settlementPreview').innerHTML = `
    <div class="s-row"><span>Gross Total</span><span>${fmt(s.grossTotal)}</span></div>
    <div class="s-row"><span>Discount (${s.discountPct}%)</span><span>- ${fmt(s.discountAmount)}</span></div>
    <div class="s-row sub"><span>Bal after Discount</span><span>${fmt(s.afterDiscount)}</span></div>
    <div class="s-row"><span>Rebate (${s.rebatePct}% after Disc)</span><span>- ${fmt(s.rebateAmount)}</span></div>
    <div class="s-row sub"><span>Bal after Rebate</span><span>${fmt(s.afterRebate)}</span></div>
    <div class="s-row"><span>VAT (${s.vatPct}% on Rebate)</span><span>+ ${fmt(s.vatAmount)}</span></div>
    <div class="s-row sub"><span>Bal after VAT</span><span>${fmt(s.afterVat)}</span></div>
    <div class="s-row"><span>Transportation</span><span>+ ${fmt(s.transportation)}</span></div>
    <div class="s-row final"><span>FINAL AMOUNT</span><span>${fmt(s.finalAmount)}</span></div>
    <hr style="border:none;border-top:1px solid #e2e8f0;margin:6px 0;" />
    <div class="s-row"><span>Previous Balance Owing</span><span>+ ${fmt(s.previousBalance)}</span></div>
    <div class="s-row sub"><span>Total Payable</span><span>${fmt(s.totalPayable)}</span></div>
    <div class="s-row"><span>Amount Paid</span><span>- ${fmt(s.amountPaid)}</span></div>
    <div class="s-row ${owingClass}"><span>CURRENT BALANCE OWING</span><span>${fmt(s.currentBalance)}</span></div>
  `;
}

async function loadCustomerRatesIntoProcess() {
  const name = document.getElementById('pCustomerName').value.trim();
  if (!name) return;
  const info = await api.getCustomer(name);
  document.getElementById('pDiscountPct').value = info.customer.discountPct;
  document.getElementById('pRebatePct').value = info.customer.rebatePct;
  document.getElementById('pVatPct').value = info.customer.vatPct;
  document.getElementById('pTransport').value = info.customer.defaultTransport || 0;
  await updateSettlementPreview();
}

async function openCustomerStatement(name) {
  const st = await api.getCustomerStatement(name);
  appState.selectedCustomerForStatement = name;
  document.getElementById('statementCard').classList.remove('hidden');
  document.getElementById('statementTitle').textContent = `Statement of Account — ${st.customer.name} (Owing: ${fmt(st.balance.currentOwing)})`;
  document.getElementById('statementBody').innerHTML = st.transactions.length
    ? st.transactions
        .map(
          (tx) => `<tr>
            <td>${tx.date}</td>
            <td><strong>${tx.ref}</strong></td>
            <td>${tx.description}</td>
            <td class="num">${tx.debit ? fmt(tx.debit) : '-'}</td>
            <td class="num">${tx.credit ? fmt(tx.credit) : '-'}</td>
            <td class="num"><strong>${fmt(tx.runningBalance)}</strong></td>
          </tr>`
        )
        .join('')
    : '<tr><td colspan="6" class="muted">No transactions recorded yet.</td></tr>';
}

// =========================================================================
// EVENT LISTENERS
// =========================================================================
document.querySelectorAll('.nav-item').forEach((btn) => {
  btn.addEventListener('click', () => switchView(btn.dataset.view));
});

document.querySelectorAll('[data-jump]').forEach((btn) => {
  btn.addEventListener('click', () => switchView(btn.dataset.jump));
});

document.getElementById('dashNewInvoiceBtn').addEventListener('click', () => switchView('process'));
document.getElementById('dashRecordPaymentBtn').addEventListener('click', () => {
  document.getElementById('mPayDate').value = new Date().toISOString().slice(0, 10);
  document.getElementById('paymentModal').classList.remove('hidden');
});

// Drop zone
const dz = document.getElementById('dropZone');
dz.addEventListener('dragover', (e) => {
  e.preventDefault();
  dz.classList.add('dragover');
});
dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
dz.addEventListener('drop', (e) => {
  e.preventDefault();
  dz.classList.remove('dragover');
  const file = e.dataTransfer.files[0];
  if (file && file.path) handleExcelSelected(file.path);
});
document.getElementById('browseExcelBtn').addEventListener('click', async () => {
  const fp = await api.pickExcelFile();
  if (fp) handleExcelSelected(fp);
});

// Live recalculation inputs
['pDiscountPct', 'pRebatePct', 'pVatPct', 'pTransport', 'pAmountPaid', 'allowRevisionChk'].forEach((id) => {
  document.getElementById(id).addEventListener('input', updateSettlementPreview);
  document.getElementById(id).addEventListener('change', updateSettlementPreview);
});
document.getElementById('pCustomerName').addEventListener('change', loadCustomerRatesIntoProcess);

document.getElementById('saveCustomerRatesBtn').addEventListener('click', async () => {
  const name = document.getElementById('pCustomerName').value.trim();
  if (!name) return alert('Enter a Customer Name first.');
  await api.upsertCustomer({
    name,
    discountPct: document.getElementById('pDiscountPct').value,
    rebatePct: document.getElementById('pRebatePct').value,
    vatPct: document.getElementById('pVatPct').value,
    defaultTransport: document.getElementById('pTransport').value,
  });
  await refreshDashboard();
  showToast(`Saved default rates for ${name.toUpperCase()}`);
});

document.getElementById('saveExportInvoiceBtn').addEventListener('click', async () => {
  if (!appState.loadedInvoice) return;
  const invoiceNo = document.getElementById('pInvoiceNo').value.trim();
  const customerName = document.getElementById('pCustomerName').value.trim();
  if (!invoiceNo || !customerName) {
    return alert('Invoice Number and Customer Name are required.');
  }
  const allowRevision = document.getElementById('allowRevisionChk').checked;
  const revisionReason = document.getElementById('pRevisionReason').value.trim();
  if (allowRevision && !revisionReason) {
    return alert('Please enter a Revision Reason before replacing an existing invoice.');
  }
  const useComputedGross = document.getElementById('useComputedGrossChk')?.checked || false;
  try {
    const res = await api.saveAndExportInvoice({
      sourceFilePath: appState.loadedInvoice.filePath,
      parsed: appState.loadedInvoice.parsed,
      invoiceNo,
      invoiceDate: document.getElementById('pInvoiceDate').value.trim(),
      customerName,
      discountPct: Number(document.getElementById('pDiscountPct').value || 0),
      rebatePct: Number(document.getElementById('pRebatePct').value || 0),
      vatPct: Number(document.getElementById('pVatPct').value || 0),
      transportation: Number(document.getElementById('pTransport').value || 0),
      amountPaid: Number(document.getElementById('pAmountPaid').value || 0),
      paymentDate: document.getElementById('pPaymentDate').value.trim(),
      paymentRef: document.getElementById('pPaymentRef').value.trim(),
      allowRevision,
      revisionReason,
      useComputedGross,
    });
    const box = document.getElementById('exportResultBox');
    box.classList.remove('hidden');
    box.innerHTML = `
      <div>
        <strong>✓ Saved & Continued Excel${res.pdfPath ? ' + PDF' : ''} Created!</strong><br/>
        <span class="muted">${res.continuedPath}</span>
      </div>
      <div class="header-actions">
        ${res.pdfPath ? '<button class="btn btn-secondary btn-sm" id="openExportedPdfBtn">Open PDF</button>' : ''}
        <button class="btn btn-primary btn-sm" id="openExportedNowBtn">Open Excel</button>
      </div>
    `;
    document.getElementById('openExportedNowBtn').addEventListener('click', () => api.openPath(res.continuedPath));
    if (res.pdfPath) {
      document.getElementById('openExportedPdfBtn').addEventListener('click', () => api.openPath(res.pdfPath));
    }
    await refreshDashboard();
    showToast(`Invoice ${res.record.invoiceNo} saved & synced!`);
  } catch (err) {
    if (String(err.message).includes('DUPLICATE_INVOICE')) {
      alert('This Invoice Number already exists! Check "Revise / Replace existing invoice" above if you want to update it.');
    } else {
      alert(`Error: ${err.message}`);
    }
  }
});

// Delegated table clicks
document.body.addEventListener('click', async (e) => {
  if (e.target.closest('.cust-link')) {
    e.preventDefault();
    const name = e.target.closest('.cust-link').dataset.cust;
    switchView('customers');
    await openCustomerStatement(name);
  }
  if (e.target.classList.contains('view-stmt-btn')) {
    await openCustomerStatement(e.target.dataset.cust);
  }
  if (e.target.classList.contains('edit-cust-btn')) {
    const info = await api.getCustomer(e.target.dataset.cust);
    const c = info.customer;
    const bal = info.balance || {};
    const hasTx = (bal.invoiceCount || 0) > 0 || (bal.paymentCount || 0) > 0;
    const nameEl = document.getElementById('mCustName');
    const openEl = document.getElementById('mCustOpening');
    nameEl.value = c.name;
    nameEl.readOnly = true;
    openEl.value = c.openingBalance || 0;
    openEl.readOnly = hasTx;
    openEl.title = hasTx ? 'Locked after invoices or payments exist' : '';
    document.getElementById('mCustDisc').value = c.discountPct;
    document.getElementById('mCustRebate').value = c.rebatePct;
    document.getElementById('mCustVat').value = c.vatPct;
    document.getElementById('mCustPhone').value = c.phone || '';
    document.getElementById('mCustTransport').value = c.defaultTransport || 0;
    document.getElementById('mCustNotes').value = c.notes || '';
    document.getElementById('customerModal').classList.remove('hidden');
  }
  if (e.target.classList.contains('view-revs-btn')) {
    const invNo = e.target.dataset.inv;
    const list = (appState.dashboard && (appState.dashboard.allInvoices || appState.dashboard.recentInvoices)) || [];
    const inv = list.find((x) => x.invoiceNo === invNo);
    if (inv) {
      document.getElementById('revisionModalTitle').textContent = `Revision History — ${inv.invoiceNo}`;
      document.getElementById('revisionModalBody').innerHTML = (inv.revisions || [])
        .map(
          (rv) => `<tr>
            <td>${new Date(rv.revisedAt).toLocaleString()}</td>
            <td>${rv.reason || 'Invoice revised'}</td>
            <td class="num">${fmt(rv.previousSettlement?.finalAmount)}</td>
            <td class="num">${fmt(rv.previousSettlement?.amountPaid)}</td>
            <td class="num">${fmt(rv.previousSettlement?.currentBalance)}</td>
          </tr>`
        )
        .join('');
      document.getElementById('revisionModal').classList.remove('hidden');
    }
  }
  if (e.target.classList.contains('open-inv-xlsx-btn')) {
    try {
      await api.reExportInvoice(e.target.dataset.inv);
    } catch (err) {
      alert(err.message);
    }
  }
  if (e.target.classList.contains('open-inv-pdf-btn')) {
    try {
      await api.reExportInvoicePdf(e.target.dataset.inv);
    } catch (err) {
      alert(err.message);
    }
  }
  if (e.target.dataset.closeModal) {
    document.getElementById(e.target.dataset.closeModal).classList.add('hidden');
  }
});

// Modals
document.getElementById('openCustomerModalBtn').addEventListener('click', () => {
  const s = (appState.dashboard && appState.dashboard.settings) || {};
  const nameEl = document.getElementById('mCustName');
  const openEl = document.getElementById('mCustOpening');
  nameEl.value = '';
  nameEl.readOnly = false;
  openEl.value = 0;
  openEl.readOnly = false;
  openEl.title = '';
  document.getElementById('mCustDisc').value = s.defaultDiscountPct ?? 6;
  document.getElementById('mCustRebate').value = s.defaultRebatePct ?? 14;
  document.getElementById('mCustVat').value = s.defaultVatPct ?? 7.5;
  document.getElementById('mCustPhone').value = '';
  document.getElementById('mCustTransport').value = 0;
  document.getElementById('mCustNotes').value = '';
  document.getElementById('customerModal').classList.remove('hidden');
});

document.getElementById('saveCustomerModalBtn').addEventListener('click', async () => {
  const name = document.getElementById('mCustName').value.trim();
  if (!name) return alert('Customer Name is required.');
  await api.upsertCustomer({
    name,
    discountPct: document.getElementById('mCustDisc').value,
    rebatePct: document.getElementById('mCustRebate').value,
    vatPct: document.getElementById('mCustVat').value,
    openingBalance: document.getElementById('mCustOpening').value,
    phone: document.getElementById('mCustPhone').value,
    defaultTransport: document.getElementById('mCustTransport').value,
    notes: document.getElementById('mCustNotes').value,
  });
  document.getElementById('customerModal').classList.add('hidden');
  await refreshDashboard();
  showToast('Customer saved');
});

document.getElementById('openPaymentModalBtn').addEventListener('click', () => {
  document.getElementById('mPayDate').value = new Date().toISOString().slice(0, 10);
  document.getElementById('mPayAmount').value = '';
  document.getElementById('mPayRef').value = '';
  document.getElementById('mPayNotes').value = '';
  document.getElementById('paymentModal').classList.remove('hidden');
});

document.getElementById('savePaymentModalBtn').addEventListener('click', async () => {
  try {
    const cust = document.getElementById('mPayCustomer').value;
    const amt = Number(document.getElementById('mPayAmount').value || 0);
    await api.recordPayment({
      customerName: cust,
      amount: amt,
      paymentDate: document.getElementById('mPayDate').value,
      reference: document.getElementById('mPayRef').value,
      notes: document.getElementById('mPayNotes').value,
    });
    document.getElementById('paymentModal').classList.add('hidden');
    await refreshDashboard();
    if (appState.selectedCustomerForStatement === cust) {
      await openCustomerStatement(cust);
    }
    showToast(`Recorded payment of ${fmt(amt)} for ${cust}`);
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById('exportStatementBtn').addEventListener('click', async () => {
  if (!appState.selectedCustomerForStatement) return;
  try {
    await api.exportCustomerStatement(appState.selectedCustomerForStatement, 'xlsx');
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById('exportStatementPdfBtn').addEventListener('click', async () => {
  if (!appState.selectedCustomerForStatement) return;
  try {
    await api.exportCustomerStatement(appState.selectedCustomerForStatement, 'pdf');
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById('exportMasterXlsxBtn').addEventListener('click', async () => {
  try {
    await api.exportMasterLedger('xlsx');
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById('exportMasterPdfBtn').addEventListener('click', async () => {
  try {
    await api.exportMasterLedger('pdf');
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById('invoiceSearchInput').addEventListener('input', renderAllInvoicesTable);

// Backup & Drive
document.getElementById('connectDriveBtn').addEventListener('click', async () => {
  const clientId = document.getElementById('oauthClientIdInput').value.trim();
  const clientSecret = document.getElementById('oauthClientSecretInput').value.trim();
  if (!clientId || !clientSecret) {
    return alert('Please enter your Google OAuth Client ID and Client Secret first.');
  }
  try {
    showToast('Opening Google Sign-In in your browser...');
    const auth = await api.connectGoogleDrive({ clientId, clientSecret });
    await refreshDashboard();
    showToast(`Connected to Google Drive (${auth.userEmail || 'Success'})!`);
  } catch (err) {
    alert(`Google Drive connection failed: ${err.message}`);
  }
});

document.getElementById('disconnectDriveBtn').addEventListener('click', async () => {
  if (!confirm('Disconnect Google Drive from vtracking?')) return;
  await api.disconnectGoogleDrive();
  await refreshDashboard();
  showToast('Google Drive disconnected');
});

document.getElementById('loadCloudBackupsBtn').addEventListener('click', async () => {
  try {
    const files = await api.listDriveBackups();
    const body = document.getElementById('cloudBackupsBody');
    body.innerHTML = files.length
      ? files
          .map(
            (f) => `<tr>
              <td><strong>${f.name}</strong></td>
              <td>${new Date(f.modifiedTime).toLocaleString()}</td>
              <td><button class="btn btn-sm btn-danger restore-cloud-btn" data-file-id="${f.id}" data-file-name="${f.name}">Restore</button></td>
            </tr>`
          )
          .join('')
      : '<tr><td colspan="3" class="muted">No backups found in /vtracking_Backups yet.</td></tr>';
  } catch (err) {
    alert(err.message);
  }
});

document.getElementById('cloudBackupsBody').addEventListener('click', async (e) => {
  if (!e.target.classList.contains('restore-cloud-btn')) return;
  const fileId = e.target.dataset.fileId;
  const fileName = e.target.dataset.fileName;
  if (!confirm(`Restore ledger from Google Drive backup "${fileName}"?`)) return;
  try {
    await api.restoreDriveBackup(fileId);
    await refreshDashboard();
    showToast(`Restored from ${fileName}!`);
  } catch (err) {
    alert(`Restore failed: ${err.message}`);
  }
});

document.getElementById('autoSyncChk').addEventListener('change', async (e) => {
  await api.updateSettings({ autoSyncOnSave: e.target.checked });
  showToast('Auto-sync preference saved');
});

document.getElementById('saveGlobalDefaultsBtn').addEventListener('click', async () => {
  await api.updateSettings({
    defaultDiscountPct: Number(document.getElementById('gDefDisc').value || 0),
    defaultRebatePct: Number(document.getElementById('gDefRebate').value || 0),
    defaultVatPct: Number(document.getElementById('gDefVat').value || 0),
  });
  await refreshDashboard();
  showToast('Global default rates updated!');
});

async function runSyncNow() {
  const res = await api.syncBackupNow();
  const box = document.getElementById('syncStatusBox');
  box.classList.remove('hidden');
  box.className = res.driveSynced ? 'banner ok' : 'banner warn';
  box.textContent = res.message;
  await refreshDashboard();
  showToast(res.driveSynced ? 'Google Drive backup verified!' : 'Local backup saved');
}

document.getElementById('syncNowBtn').addEventListener('click', runSyncNow);
document.getElementById('sidebarSyncBtn').addEventListener('click', runSyncNow);

document.getElementById('openDataDirBtn').addEventListener('click', () => {
  if (appState.dashboard && appState.dashboard.dataDir) {
    api.openPath(appState.dashboard.dataDir);
  }
});

document.getElementById('restoreBackupBtn').addEventListener('click', async () => {
  if (!confirm('Restoring a backup replaces your current ledger with the backup snapshot. Continue?')) return;
  try {
    const res = await api.restoreBackupFile();
    if (res) {
      await refreshDashboard();
      showToast('Backup restored successfully!');
    }
  } catch (err) {
    alert(`Restore failed: ${err.message}`);
  }
});

refreshDashboard();
