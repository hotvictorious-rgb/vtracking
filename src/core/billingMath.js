/**
 * Exact kobo-safe billing & audit math engine.
 * All currency sums/differences operate on integer kobo (1 Naira = 100 kobo)
 * to eliminate IEEE-754 floating-point drift.
 */

export function toKobo(value) {
  const num = Number(value || 0);
  if (!Number.isFinite(num)) {
    throw new Error(`Invalid numeric value: ${value}`);
  }
  return Math.round((num + Math.sign(num) * 1e-9) * 100);
}

export function fromKobo(kobo) {
  return Math.round(kobo) / 100;
}

export function round2(value) {
  return fromKobo(toKobo(value));
}

export function pctOfKobo(baseKobo, pct) {
  const rate = Number(pct || 0);
  if (!Number.isFinite(rate) || rate < 0) {
    throw new Error(`Invalid percentage: ${pct}`);
  }
  // Exact half-up rounding to nearest kobo
  const raw = (baseKobo * rate) / 100;
  return Math.round(raw + Math.sign(raw) * 1e-9);
}

/**
 * Computes the full continued invoice settlement:
 * Gross Total
 *   - Discount% (on Gross Total)
 *   = Total After Discount
 *   - Rebate% (on Bal after Discount)
 *   = Bal after Rebate
 *   + VAT% (STRICTLY on Rebate Amount)
 *   = Bal after VAT
 *   + Transportation
 *   = Final Invoice Amount
 *   + Previous Balance Owing
 *   = Total Payable
 *   - Amount Paid
 *   = Current Balance Owing
 */
export function computeSettlement({
  grossTotal,
  discountPct = 6,
  rebatePct = 14,
  vatPct = 7.5,
  transportation = 0,
  previousBalance = 0,
  amountPaid = 0,
}) {
  const grossKobo = toKobo(grossTotal);
  const discountKobo = pctOfKobo(grossKobo, discountPct);
  const afterDiscountKobo = grossKobo - discountKobo;

  const rebateKobo = pctOfKobo(afterDiscountKobo, rebatePct);
  const afterRebateKobo = afterDiscountKobo - rebateKobo;

  // Single strict path: VAT is calculated strictly on the Rebate amount
  const vatKobo = pctOfKobo(rebateKobo, vatPct);
  const afterVatKobo = afterRebateKobo + vatKobo;

  const transportKobo = toKobo(transportation);
  const finalAmountKobo = afterVatKobo + transportKobo;

  const prevBalanceKobo = toKobo(previousBalance);
  const totalPayableKobo = finalAmountKobo + prevBalanceKobo;

  const paidKobo = toKobo(amountPaid);
  const currentBalanceKobo = totalPayableKobo - paidKobo;

  return {
    discountPct: Number(discountPct),
    rebatePct: Number(rebatePct),
    vatPct: Number(vatPct),
    grossTotal: fromKobo(grossKobo),
    discountAmount: fromKobo(discountKobo),
    afterDiscount: fromKobo(afterDiscountKobo),
    rebateAmount: fromKobo(rebateKobo),
    afterRebate: fromKobo(afterRebateKobo),
    vatAmount: fromKobo(vatKobo),
    afterVat: fromKobo(afterVatKobo),
    transportation: fromKobo(transportKobo),
    finalAmount: fromKobo(finalAmountKobo),
    previousBalance: fromKobo(prevBalanceKobo),
    totalPayable: fromKobo(totalPayableKobo),
    amountPaid: fromKobo(paidKobo),
    currentBalance: fromKobo(currentBalanceKobo),
  };
}

/**
 * Audits parsed supplier invoice rows and totals for any arithmetic errors.
 * Returns { ok: boolean, errors: string[], computedQty: number, computedGrossTotal: number }.
 */
export function auditParsedInvoice(parsed) {
  const errors = [];
  let computedQty = 0;
  let computedAmountKobo = 0;
  let computedAfterDiscKobo = 0;

  for (const item of parsed.items || []) {
    const qty = Number(item.qty || 0);
    const priceKobo = toKobo(item.price || 0);
    const expectedAmtKobo = Math.round(priceKobo * qty);
    const actualAmtKobo = toKobo(item.amount || 0);

    computedQty += qty;
    computedAmountKobo += actualAmtKobo;

    // Only flag line amount mismatch if price or amount is non-zero
    if (Math.abs(expectedAmtKobo - actualAmtKobo) > 1) {
      errors.push(
        `Row ${item.sn || '?'} (${item.densityColor || item.product}): Price (${fromKobo(priceKobo).toLocaleString()}) × QTY (${qty}) = ${fromKobo(expectedAmtKobo).toLocaleString()}, but sheet has ${fromKobo(actualAmtKobo).toLocaleString()}.`
      );
    }

    // Supplier uses DISC 1.0 (100%) = 100% payable, 0 = FOC
    const discFactor = item.discRate !== null && item.discRate !== undefined ? Number(item.discRate) : 1;
    const expectedAfterDiscKobo = Math.round(actualAmtKobo * discFactor + 1e-9);
    const actualAfterDiscKobo = toKobo(item.amountAfterDisc || 0);
    computedAfterDiscKobo += actualAfterDiscKobo;

    if (Math.abs(expectedAfterDiscKobo - actualAfterDiscKobo) > 1) {
      errors.push(
        `Row ${item.sn || '?'} (${item.densityColor || item.product}): Amount × DISC (${Math.round(discFactor * 100)}%) = ${fromKobo(expectedAfterDiscKobo).toLocaleString()}, but sheet has ${fromKobo(actualAfterDiscKobo).toLocaleString()}.`
      );
    }
  }

  if (parsed.declaredTotalQty !== null && parsed.declaredTotalQty !== undefined) {
    if (Math.abs(computedQty - Number(parsed.declaredTotalQty)) > 1e-6) {
      errors.push(
        `Total QTY mismatch: item quantities sum to ${computedQty}, but sheet TOTAL QTY is ${parsed.declaredTotalQty}.`
      );
    }
  }

  if (parsed.declaredTotal !== null && parsed.declaredTotal !== undefined) {
    const declaredTotalKobo = toKobo(parsed.declaredTotal);
    if (Math.abs(computedAfterDiscKobo - declaredTotalKobo) > 1) {
      errors.push(
        `Gross TOTAL mismatch: items sum to ${fromKobo(computedAfterDiscKobo).toLocaleString()}, but sheet TOTAL is ${fromKobo(declaredTotalKobo).toLocaleString()}.`
      );
    }
  }

  if (
    parsed.declaredTotal !== null &&
    parsed.declaredTotal !== undefined &&
    parsed.declaredReceived !== null &&
    parsed.declaredReceived !== undefined &&
    parsed.declaredUnpaid !== null &&
    parsed.declaredUnpaid !== undefined
  ) {
    const expectedUnpaid = toKobo(parsed.declaredTotal) - toKobo(parsed.declaredReceived);
    const actualUnpaid = toKobo(parsed.declaredUnpaid);
    if (Math.abs(expectedUnpaid - actualUnpaid) > 1) {
      errors.push(
        `Supplier Unpaid mismatch: Total - Received = ${fromKobo(expectedUnpaid).toLocaleString()}, but sheet Total Unpaid is ${fromKobo(actualUnpaid).toLocaleString()}.`
      );
    }
  }

  return {
    ok: errors.length === 0,
    errors,
    computedQty,
    computedGrossTotal: fromKobo(computedAfterDiscKobo),
  };
}
