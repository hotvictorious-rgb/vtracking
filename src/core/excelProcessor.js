import { execFile } from 'child_process';
import fs from 'fs';
import os from 'os';
import path from 'path';
import { promisify } from 'util';
import ExcelJS from 'exceljs';
import { auditParsedInvoice, toKobo } from './billingMath.js';

const execFileAsync = promisify(execFile);

const NAIRA_FMT = '₦#,##0.00';
const PCT_FMT = '0.0%';

function cellText(cell) {
  if (!cell) return '';
  const v = cell.value;
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if (v.result !== undefined) return String(v.result ?? '').trim();
    if (v.richText) return v.richText.map((t) => t.text).join('').trim();
    if (v.text) return String(v.text).trim();
    if (v instanceof Date) {
      const dd = String(v.getDate()).padStart(2, '0');
      const mm = String(v.getMonth() + 1).padStart(2, '0');
      const yyyy = v.getFullYear();
      return `${mm}/${dd}/${yyyy}`;
    }
  }
  return String(v).trim();
}

function cellNumber(cell) {
  if (!cell) return null;
  let v = cell.value;
  if (v && typeof v === 'object' && v.result !== undefined) {
    v = v.result;
  }
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const cleaned = String(v).replace(/[₦,#,\s]/g, '').replace(/%$/, '').trim();
  if (!cleaned || cleaned === '-') return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function parseDiscRate(cell) {
  if (!cell) return 1;
  let v = cell.value;
  if (v && typeof v === 'object' && v.result !== undefined) v = v.result;
  if (v === null || v === undefined || v === '') return 1;
  if (typeof v === 'number') {
    // Excel stores 100% as 1, 0% as 0; if someone typed 100 as integer, normalize
    return v > 1.5 ? v / 100 : v;
  }
  const str = String(v).trim();
  if (str.endsWith('%')) {
    const n = Number(str.slice(0, -1).trim());
    return Number.isFinite(n) ? n / 100 : 1;
  }
  const n = Number(str);
  if (!Number.isFinite(n)) return 1;
  return n > 1.5 ? n / 100 : n;
}

function extractLabelValue(rowText, labelRegex) {
  const colonIdx = rowText.indexOf(':');
  if (colonIdx !== -1) {
    return rowText.slice(colonIdx + 1).trim();
  }
  if (labelRegex) {
    const m = rowText.match(labelRegex);
    if (m) return rowText.slice(m.index + m[0].length).trim();
  }
  return '';
}

function colLetter(colNum) {
  let n = colNum;
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - m) / 26);
  }
  return s;
}

/**
 * Parses a Top Qualitee / Zheng Fa Industry FZE supplier Excel invoice (.xlsx).
 */
export async function parseSupplierWorkbook(filePath) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const ws = wb.worksheets[0];
  if (!ws) throw new Error('The Excel file has no worksheets.');

  let invoiceNo = '';
  let invoiceDate = '';
  let consignee = '';
  let telephone = '';
  let address = '';
  let truckNo = '';

  let headerRowNum = -1;
  const colMap = {};

  // Scan top 25 rows for metadata & table header
  const maxScan = Math.min(ws.rowCount || 30, 30);
  for (let r = 1; r <= maxScan; r++) {
    const row = ws.getRow(r);
    const texts = [];
    for (let c = 1; c <= 14; c++) {
      const t = cellText(row.getCell(c));
      if (t) texts.push({ c, t });
    }

    for (let i = 0; i < texts.length; i++) {
      const { c, t } = texts[i];
      const upper = t.toUpperCase();

      if (upper.includes('INVOICE NO')) {
        const inline = extractLabelValue(t, /INVOICE\s*NO[.:]?\s*/i);
        invoiceNo = inline || (texts[i + 1] ? texts[i + 1].t : '');
      } else if (upper.startsWith('DATE:') || upper === 'DATE') {
        const inline = extractLabelValue(t);
        invoiceDate = inline || (texts[i + 1] ? texts[i + 1].t : '');
      } else if (upper.includes('CONSIGNEE COMPANY')) {
        const inline = extractLabelValue(t);
        consignee = inline || (texts[i + 1] ? texts[i + 1].t : '');
      } else if (upper.includes('TELEPHONE NUMBER')) {
        const inline = extractLabelValue(t);
        telephone = inline || (texts[i + 1] ? texts[i + 1].t : '');
      } else if (upper.includes('CONSIGNEE ADD')) {
        const inline = extractLabelValue(t);
        address = inline || (texts[i + 1] ? texts[i + 1].t : '');
      } else if (upper.includes('TRUCK NO')) {
        const inline = extractLabelValue(t);
        truckNo = inline || (texts[i + 1] ? texts[i + 1].t : '');
      }
    }

    // Detect table header row
    const joined = texts.map((x) => x.t.toUpperCase()).join(' | ');
    if (joined.includes('S/N') && joined.includes('PRODUCT') && joined.includes('QTY')) {
      headerRowNum = r;
      for (const { c, t } of texts) {
        const u = t.toUpperCase();
        if (u === 'S/N') colMap.sn = c;
        else if (u === 'PRODUCT') colMap.product = c;
        else if (u.includes('DENSITY')) colMap.densityColor = c;
        else if (u === 'SIZE') colMap.size = c;
        else if (u === 'PRICE') colMap.price = c;
        else if (u === 'QTY') colMap.qty = c;
        else if (u === 'AMOUNT') colMap.amount = c;
        else if (u === 'DISC') colMap.disc = c;
        else if (u.includes('AMOUNT AFTER DISC')) colMap.amountAfterDisc = c;
      }
      break;
    }
  }

  if (headerRowNum === -1 || !colMap.qty || !colMap.amountAfterDisc) {
    throw new Error('Could not find the standard invoice item table (S/N, Product, QTY, Amount After Disc).');
  }

  const items = [];
  let declaredTotalQty = null;
  let declaredTotal = null;
  let declaredReceived = null;
  let declaredUnpaid = null;
  let totalAnchorRow = headerRowNum + 1;
  let totalValueCol = colMap.amountAfterDisc;
  let totalValueRow = -1;
  let lastFooterRow = -1;

  for (let r = headerRowNum + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const snText = colMap.sn ? cellText(row.getCell(colMap.sn)) : '';
    const prodText = colMap.product ? cellText(row.getCell(colMap.product)) : '';
    const rowJoined = [];
    for (let c = 1; c <= 12; c++) {
      const t = cellText(row.getCell(c));
      if (t) rowJoined.push(t.toUpperCase());
    }
    const rowUpper = rowJoined.join(' ');

    if (rowUpper.includes('ACCOUNT NUMBER') || rowUpper.includes('BANK NAME') || rowUpper.includes('COMPANY SIGN')) {
      break;
    }

    // Check if this is a summary/footer row
    if (rowUpper.includes('TOTAL UNPAID')) {
      declaredUnpaid = cellNumber(row.getCell(colMap.amountAfterDisc)) ?? 0;
      lastFooterRow = r;
      continue;
    }
    if (rowUpper.includes('TOTAL RECEIVED')) {
      declaredReceived = cellNumber(row.getCell(colMap.amountAfterDisc)) ?? 0;
      lastFooterRow = r;
      continue;
    }
    if (rowUpper.includes('TOTAL:') || rowUpper === 'TOTAL' || (rowJoined.some((x) => x === 'TOTAL:' || x === 'TOTAL'))) {
      const tVal = cellNumber(row.getCell(colMap.amountAfterDisc));
      if (tVal !== null) {
        declaredTotal = tVal;
        totalValueRow = r;
      }
      lastFooterRow = r;
      continue;
    }

    // Subtotal row right under items (has QTY sum and Amount After Disc sum, no S/N)
    const snNum = Number(snText);
    if (!snText && !prodText) {
      const qVal = cellNumber(row.getCell(colMap.qty));
      const aVal = cellNumber(row.getCell(colMap.amountAfterDisc));
      if (qVal !== null && aVal !== null) {
        declaredTotalQty = qVal;
        if (declaredTotal === null) {
          declaredTotal = aVal;
          totalValueRow = r;
        }
        lastFooterRow = r;
      }
      continue;
    }

    // Valid item row
    if (Number.isFinite(snNum) || prodText) {
      const price = cellNumber(row.getCell(colMap.price)) ?? 0;
      const qty = cellNumber(row.getCell(colMap.qty)) ?? 0;
      const amount = cellNumber(row.getCell(colMap.amount)) ?? 0;
      const discRate = parseDiscRate(row.getCell(colMap.disc));
      const amountAfterDisc = cellNumber(row.getCell(colMap.amountAfterDisc)) ?? 0;

      items.push({
        rowNumber: r,
        sn: snText || String(items.length + 1),
        product: prodText,
        densityColor: colMap.densityColor ? cellText(row.getCell(colMap.densityColor)) : '',
        size: colMap.size ? cellText(row.getCell(colMap.size)) : '',
        price,
        qty,
        amount,
        discRate,
        amountAfterDisc,
      });
      totalAnchorRow = r + 1;
    }
  }

  const insertAtRow = (lastFooterRow > 0 ? lastFooterRow : totalAnchorRow) + 1;
  if (totalValueRow === -1) {
    totalValueRow = items.length ? items[items.length - 1].rowNumber + 1 : headerRowNum + 1;
  }

  const parsed = {
    sheetName: ws.name,
    invoiceNo: invoiceNo || '',
    invoiceDate: invoiceDate || '',
    consignee: consignee || '',
    telephone,
    address,
    truckNo,
    headerRowNum,
    colMap,
    items,
    declaredTotalQty,
    declaredTotal,
    declaredReceived: declaredReceived ?? 0,
    declaredUnpaid,
    totalValueRow,
    totalValueCol,
    insertAtRow,
  };

  parsed.audit = auditParsedInvoice(parsed);
  if (parsed.declaredTotal === null) {
    parsed.declaredTotal = parsed.audit.computedGrossTotal;
  }
  return parsed;
}

/**
 * Option A Exporter:
 * Opens a copy of the exact supplier .xlsx file, inserts the continuation
 * calculation + customer owing rows cleanly below Total Unpaid (preserving all
 * logos, styles, and shifting bank/signature merged blocks down safely),
 * and writes live Excel ROUND(..., 2) formulas.
 */
export async function exportContinuedWorkbook({
  sourcePath,
  outputPath,
  parsed,
  settlement,
  consigneeOverride,
  invoiceNoOverride,
  paymentNote,
}) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(sourcePath);
  wb.calcProperties.fullCalcOnLoad = true;
  const ws = wb.worksheets[0];

  // Force clean 1-page A4 fit and clear any supplier printArea/scale so continued rows never split or clip
  ws.pageSetup = {
    ...(ws.pageSetup || {}),
    paperSize: 9,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1,
    margins: { left: 0.35, right: 0.35, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
  };
  delete ws.pageSetup.printArea;
  delete ws.pageSetup.scale;
  ws.views = [{ ...(ws.views?.[0] || {}), showGridLines: true }];

  let insertAt = parsed.insertAtRow;
  const rowsToInsert = 14; // header + 8 billing rows + spacer + 4 balance rows

  // Ensure insertAt never lands inside an existing merge (e.g. left RECEIVED box extending below Total Unpaid)
  const existingMerges = [...(ws.model.merges || [])];
  let adjusted = true;
  while (adjusted) {
    adjusted = false;
    for (const rangeStr of existingMerges) {
      const [tl, br] = rangeStr.split(':');
      const tlMatch = tl.match(/^([A-Z]+)(\d+)$/);
      const brMatch = br.match(/^([A-Z]+)(\d+)$/);
      if (!tlMatch || !brMatch) continue;
      const r1 = Number(tlMatch[2]);
      const r2 = Number(brMatch[2]);
      if (r1 < insertAt && r2 >= insertAt) {
        insertAt = r2 + 1;
        adjusted = true;
      }
    }
  }

  // Preserve and shift merged cells below insertAt so Excel never reports merge conflicts
  const shiftedMerges = [];
  for (const rangeStr of existingMerges) {
    const [tl, br] = rangeStr.split(':');
    const tlMatch = tl.match(/^([A-Z]+)(\d+)$/);
    const brMatch = br.match(/^([A-Z]+)(\d+)$/);
    if (!tlMatch || !brMatch) continue;
    const r1 = Number(tlMatch[2]);
    const r2 = Number(brMatch[2]);
    if (r1 >= insertAt) {
      ws.unMergeCells(rangeStr);
      shiftedMerges.push(`${tlMatch[1]}${r1 + rowsToInsert}:${brMatch[1]}${r2 + rowsToInsert}`);
    }
  }

  // Insert blank rows
  const blanks = Array.from({ length: rowsToInsert }, () => []);
  ws.spliceRows(insertAt, 0, ...blanks);

  // Re-apply shifted merges
  for (const m of shiftedMerges) {
    ws.mergeCells(m);
  }

  const valCol = parsed.totalValueCol || 9; // Col I normally
  const valL = colLetter(valCol);
  const rateCol = Math.max(1, valCol - 1); // Col H normally
  const rateL = colLetter(rateCol);
  const labelEndCol = Math.max(2, rateCol - 1); // Col G
  const labelStartCol = Math.max(1, labelEndCol - 3); // Col D (wider so labels never clip)
  const labelStartL = colLetter(labelStartCol);
  const labelEndL = colLetter(labelEndCol);

  // Ensure rate & value columns are wide enough for percentages and Naira totals
  const rateColumnObj = ws.getColumn(rateCol);
  if (!rateColumnObj.width || rateColumnObj.width < 11) rateColumnObj.width = 11;
  const valColumnObj = ws.getColumn(valCol);
  if (!valColumnObj.width || valColumnObj.width < 20) valColumnObj.width = 20;

  // Reference cell for Gross Total in Excel
  const grossRef = `${valL}${parsed.totalValueRow}`;

  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FF94A3B8' } },
    left: { style: 'thin', color: { argb: 'FF94A3B8' } },
    bottom: { style: 'thin', color: { argb: 'FF94A3B8' } },
    right: { style: 'thin', color: { argb: 'FF94A3B8' } },
  };
  const boldBox = {
    top: { style: 'medium', color: { argb: 'FF0F172A' } },
    left: { style: 'medium', color: { argb: 'FF0F172A' } },
    bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
    right: { style: 'medium', color: { argb: 'FF0F172A' } },
  };

  // Title banner
  const rBanner = insertAt;
  ws.mergeCells(`${labelStartL}${rBanner}:${valL}${rBanner}`);
  const bannerCell = ws.getCell(`${labelStartL}${rBanner}`);
  bannerCell.value = 'CONTINUED BILLING & BALANCE';
  bannerCell.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
  bannerCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
  bannerCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  ws.getRow(rBanner).height = 22;

  // Balanced Left-Hand Audit Summary Box (Cols A..labelStartCol-1)
  if (labelStartCol > 2) {
    const leftEndL = colLetter(labelStartCol - 1);
    ws.mergeCells(`A${rBanner}:${leftEndL}${rBanner}`);
    const lh = ws.getCell(`A${rBanner}`);
    lh.value = 'AUDIT & SETTLEMENT SUMMARY';
    lh.font = { bold: true, size: 9, color: { argb: 'FF1E293B' } };
    lh.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    lh.alignment = { horizontal: 'center', vertical: 'middle' };

    ws.mergeCells(`A${rBanner + 1}:${leftEndL}${rBanner + 8}`);
    const lb = ws.getCell(`A${rBanner + 1}`);
    lb.value = [
      `Customer: ${consigneeOverride || parsed.consignee || '-'}`,
      `Invoice No.: ${invoiceNoOverride || parsed.invoiceNo || '-'}`,
      `Rates: Disc ${settlement.discountPct}% | Rebate ${settlement.rebatePct}% | VAT ${settlement.vatPct}%`,
      paymentNote ? `Payment Ref: ${paymentNote}` : 'Payment Ref: -',
      'Formula: VAT calculated strictly on Rebate',
    ].join('\n');
    lb.font = { size: 9, color: { argb: 'FF334155' } };
    lb.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
    lb.border = thinBorder;
  }

  const writeRow = (r, label, ratePct, formulaOrValue, opts = {}) => {
    ws.getRow(r).height = 19;
    ws.mergeCells(`${labelStartL}${r}:${labelEndL}${r}`);
    const lc = ws.getCell(`${labelStartL}${r}`);
    lc.value = label;
    lc.font = { bold: !!opts.bold, size: 10 };
    lc.alignment = { horizontal: 'right', vertical: 'middle' };

    const rc = ws.getCell(`${rateL}${r}`);
    if (ratePct !== null && ratePct !== undefined) {
      rc.value = Number(ratePct) / 100;
      rc.numFmt = PCT_FMT;
      rc.font = { bold: true, size: 10, color: { argb: 'FF1D4ED8' } };
      rc.alignment = { horizontal: 'center', vertical: 'middle' };
    }

    const vc = ws.getCell(`${valL}${r}`);
    if (typeof formulaOrValue === 'number') {
      vc.value = formulaOrValue;
    } else {
      vc.value = { formula: formulaOrValue };
    }
    vc.numFmt = NAIRA_FMT;
    vc.font = { bold: !!opts.bold, size: opts.size || 10, color: opts.color ? { argb: opts.color } : undefined };
    vc.alignment = { horizontal: 'right', vertical: 'middle' };

    for (let c = labelStartCol; c <= valCol; c++) {
      const cell = ws.getRow(r).getCell(c);
      cell.border = opts.box ? boldBox : thinBorder;
      if (opts.bg) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: opts.bg } };
      }
    }
  };

  const rDisc = insertAt + 1;
  const rAfterDisc = insertAt + 2;
  const rRebate = insertAt + 3;
  const rAfterRebate = insertAt + 4;
  const rVat = insertAt + 5;
  const rAfterVat = insertAt + 6;
  const rTrans = insertAt + 7;
  const rFinal = insertAt + 8;

  writeRow(rDisc, `Discount (${settlement.discountPct}%)`, settlement.discountPct, `ROUND(${grossRef}*${rateL}${rDisc},2)`);
  writeRow(rAfterDisc, 'Bal after Discount', null, `${grossRef}-${valL}${rDisc}`, { bold: true, bg: 'FFF8FAFC' });
  writeRow(rRebate, `Rebate (${settlement.rebatePct}% after Disc)`, settlement.rebatePct, `ROUND(${valL}${rAfterDisc}*${rateL}${rRebate},2)`);
  writeRow(rAfterRebate, 'Bal after Rebate', null, `${valL}${rAfterDisc}-${valL}${rRebate}`, { bold: true, bg: 'FFF8FAFC' });
  writeRow(rVat, `VAT (${settlement.vatPct}% on Rebate)`, settlement.vatPct, `ROUND(${valL}${rRebate}*${rateL}${rVat},2)`);
  writeRow(rAfterVat, 'Bal after VAT', null, `${valL}${rAfterRebate}+${valL}${rVat}`, { bold: true, bg: 'FFF8FAFC' });
  writeRow(rTrans, 'Transportation', null, settlement.transportation, { bg: 'FFEFF6FF' });
  writeRow(rFinal, 'FINAL AMOUNT', null, `${valL}${rAfterVat}+${valL}${rTrans}`, { bold: true, size: 11, bg: 'FFDBEAFE', box: true });

  // Customer Owing Block
  const rPrev = insertAt + 10;
  const rPayable = insertAt + 11;
  const rPaid = insertAt + 12;
  const rBalance = insertAt + 13;

  writeRow(rPrev, 'Previous Balance Owing', null, settlement.previousBalance, { bg: 'FFF0FDFA' });
  writeRow(rPayable, 'Total Payable', null, `${valL}${rFinal}+${valL}${rPrev}`, { bold: true, bg: 'FFF8FAFC' });
  writeRow(rPaid, `Amount Paid${paymentNote ? ` (${paymentNote})` : ''}`, null, settlement.amountPaid, { bg: 'FFEFF6FF' });
  writeRow(rBalance, 'CURRENT BALANCE OWING', null, `${valL}${rPayable}-${valL}${rPaid}`, {
    bold: true,
    size: 11,
    bg: 'FFFEF3C7',
    box: true,
    color: toKobo(settlement.currentBalance) > 0 ? 'FFB91C1C' : 'FF15803D',
  });

  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

/**
 * Converts a generated .xlsx file to a clean 1-page PDF using LibreOffice if installed.
 * Returns the PDF path or null if LibreOffice is unavailable.
 */
export async function convertXlsxToPdf(xlsxPath) {
  const sofficeCom = 'C:\\Program Files\\LibreOffice\\program\\soffice.com';
  if (!fs.existsSync(sofficeCom)) return null;

  const outDir = path.dirname(xlsxPath);
  const loProfile = path.join(os.tmpdir(), 'vtracking_lo_profile').replace(/\\/g, '/');
  await execFileAsync(sofficeCom, [
    `-env:UserInstallation=file:///${loProfile}`,
    '--headless',
    '--convert-to',
    'pdf',
    '--outdir',
    outDir,
    xlsxPath,
  ]);

  const pdfPath = xlsxPath.replace(/\.xlsx$/i, '.pdf');
  return fs.existsSync(pdfPath) ? pdfPath : null;
}

/**
 * Exports a portable Master Excel Ledger (.xlsx) with Customers + Invoices + Payments.
 */
export async function exportMasterLedgerWorkbook({ summary, customers, invoices, payments, outputPath }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'vtracking';
  wb.calcProperties.fullCalcOnLoad = true;

  // Sheet 1: Customers
  const cs = wb.addWorksheet('Customers_Owing', {
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  cs.columns = [
    { header: 'Customer Name', width: 22 },
    { header: 'Discount %', width: 12 },
    { header: 'Rebate %', width: 12 },
    { header: 'VAT %', width: 12 },
    { header: 'Opening Balance', width: 18 },
    { header: 'Total Final Invoiced', width: 20 },
    { header: 'Total Paid', width: 18 },
    { header: 'Current Owing', width: 20 },
    { header: 'Status', width: 14 },
  ];
  cs.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  cs.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
  for (const c of customers) {
    const row = cs.addRow([
      c.name,
      c.discountPct / 100,
      c.rebatePct / 100,
      c.vatPct / 100,
      c.openingBalance,
      c.totalInvoiced,
      c.totalPaid,
      c.currentOwing,
      c.currentOwing > 0.01 ? 'OWING' : c.currentOwing < -0.01 ? 'CREDIT' : 'CLEARED',
    ]);
    row.getCell(2).numFmt = PCT_FMT;
    row.getCell(3).numFmt = PCT_FMT;
    row.getCell(4).numFmt = PCT_FMT;
    for (let i = 5; i <= 8; i++) row.getCell(i).numFmt = NAIRA_FMT;
  }

  // Sheet 2: Invoices
  const is = wb.addWorksheet('Invoices', {
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  is.columns = [
    { header: 'Invoice No.', width: 16 },
    { header: 'Invoice Date', width: 14 },
    { header: 'Customer', width: 20 },
    { header: 'Gross Total', width: 18 },
    { header: 'Discount %', width: 12 },
    { header: 'After Discount', width: 18 },
    { header: 'Rebate %', width: 12 },
    { header: 'After Rebate', width: 18 },
    { header: 'VAT %', width: 12 },
    { header: 'After VAT', width: 18 },
    { header: 'Transportation', width: 16 },
    { header: 'Final Amount', width: 18 },
    { header: 'Paid on Invoice', width: 18 },
    { header: 'Invoice Balance', width: 18 },
    { header: 'Revisions', width: 10 },
  ];
  is.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  is.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
  for (const inv of invoices) {
    const row = is.addRow([
      inv.invoiceNo,
      inv.invoiceDate,
      inv.customerName,
      inv.settlement.grossTotal,
      inv.settlement.discountPct / 100,
      inv.settlement.afterDiscount,
      inv.settlement.rebatePct / 100,
      inv.settlement.afterRebate,
      inv.settlement.vatPct / 100,
      inv.settlement.afterVat,
      inv.settlement.transportation,
      inv.settlement.finalAmount,
      inv.settlement.amountPaid,
      inv.settlement.finalAmount - inv.settlement.amountPaid,
      inv.revisions ? inv.revisions.length : 0,
    ]);
    for (const col of [4, 6, 8, 10, 11, 12, 13, 14]) row.getCell(col).numFmt = NAIRA_FMT;
    for (const col of [5, 7, 9]) row.getCell(col).numFmt = PCT_FMT;
  }

  // Sheet 3: Standalone Payments
  const ps = wb.addWorksheet('Standalone_Payments', {
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ps.columns = [
    { header: 'Payment Date', width: 14 },
    { header: 'Customer', width: 20 },
    { header: 'Amount Paid', width: 18 },
    { header: 'Bank / Reference', width: 24 },
    { header: 'Notes', width: 32 },
  ];
  ps.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ps.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
  for (const p of payments) {
    const row = ps.addRow([p.paymentDate, p.customerName, p.amount, p.reference || '', p.notes || '']);
    row.getCell(3).numFmt = NAIRA_FMT;
  }

  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

/**
 * Exports a single customer's Statement of Account (.xlsx).
 */
export async function exportCustomerStatementWorkbook({ customer, transactions, outputPath }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'vtracking';
  const ws = wb.addWorksheet('Statement', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws.columns = [
    { width: 14 },
    { width: 18 },
    { width: 34 },
    { width: 18 },
    { width: 18 },
    { width: 20 },
  ];
  ws.mergeCells('A1:F1');
  ws.getCell('A1').value = `CUSTOMER STATEMENT OF ACCOUNT — ${customer.name}`;
  ws.getCell('A1').font = { bold: true, size: 13, color: { argb: 'FF0F766E' } };

  ws.getRow(3).values = ['Date', 'Type / Ref', 'Description', 'Invoiced (Debit)', 'Paid (Credit)', 'Running Balance'];
  ws.getRow(3).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };

  for (const tx of transactions) {
    const row = ws.addRow([tx.date, tx.ref, tx.description, tx.debit || 0, tx.credit || 0, tx.runningBalance]);
    for (const c of [4, 5, 6]) row.getCell(c).numFmt = NAIRA_FMT;
  }

  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}
