/**
 * ═══════════════════════════════════════════════════════════
 *  POCOLOCO ENTERPRISE — Google Apps Script Web App
 *  Paste this entire file into your Google Sheet's Apps Script
 *  (Extensions → Apps Script → replace everything → Save → Deploy)
 * ═══════════════════════════════════════════════════════════
 */

// ── Sheet name map ──────────────────────────────────────────
const SHEETS = {
  canada:   'Canada bales',
  ghana:    'Ghana bales',
  supply:   'Supply bales',
  expenses: 'Daily Expenses',
  debtors:  'Debtors',
  deposits: 'Deposits',
};

// ── CORS helper ─────────────────────────────────────────────
function corsResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Entry point ─────────────────────────────────────────────
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action  = payload.action;

    if (action === 'sale')      return corsResponse(writeSale(payload));
    if (action === 'expense')   return corsResponse(writeExpense(payload));
    if (action === 'debtor')    return corsResponse(writeDebtor(payload));
    if (action === 'payment')   return corsResponse(writePayment(payload));
    if (action === 'deposit')   return corsResponse(writeDeposit(payload));
    if (action === 'useDeposit')return corsResponse(useDeposit(payload));
    if (action === 'read')      return corsResponse(readAll());

    return corsResponse({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return corsResponse({ ok: false, error: err.toString() });
  }
}

function doGet(e) {
  // Allow read via GET for quick dashboard refresh
  if (e.parameter.action === 'read') return corsResponse(readAll());
  return corsResponse({ ok: true, message: 'Pocoloco API is live ✓' });
}

// ═══════════════════════════════════════════════════════════
//  WRITE SALE
//  Appends rows to Canada bales / Ghana bales / Supply bales
// ═══════════════════════════════════════════════════════════
function writeSale(p) {
  /*
    p = {
      action, date, customer, contact, txType, notes,
      paid, owing,
      items: [{ code, name, qty, price, cat, baleType }]
    }
  */
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const date = new Date(p.date + 'T00:00:00');

  // Group items by sheet
  const groups = { canada: [], ghana: [], supply: [] };
  (p.items || []).forEach(item => {
    const cat = (item.cat || '').toLowerCase();
    if (cat.includes('canada'))       groups.canada.push(item);
    else if (cat === 'ghana')         groups.ghana.push(item);
    else if (cat.includes('supply'))  groups.supply.push(item);
  });

  const total = (p.items || []).reduce((t, i) => t + i.qty * i.price, 0);

  // ── Canada bales ──
  // Cols: Date | Customer | Contact | Item | Code | Qty | Price | Total | Paid | Owing | TxType | Notes
  if (groups.canada.length) {
    const ws = ss.getSheetByName(SHEETS.canada);
    groups.canada.forEach((item, idx) => {
      const lineTotal = item.qty * item.price;
      const linePaid  = idx === 0 ? (p.paid || 0) : 0;
      const lineOwing = idx === 0 ? (p.owing || 0) : 0;
      ws.appendRow([
        date,
        p.customer || '',
        p.contact  || '',
        item.name,
        item.code,
        item.qty,
        item.price,
        lineTotal,
        linePaid,
        lineOwing,
        p.txType || 'Sale',
        p.notes  || '',
      ]);
    });
  }

  // ── Ghana bales ──
  // Cols: Date | Customer | Contact | Item | Code | Qty | Price | Total | Paid | Owing | Notes
  if (groups.ghana.length) {
    const ws = ss.getSheetByName(SHEETS.ghana);
    groups.ghana.forEach((item, idx) => {
      const lineTotal = item.qty * item.price;
      const linePaid  = idx === 0 ? (p.paid || 0) : 0;
      const lineOwing = idx === 0 ? (p.owing || 0) : 0;
      ws.appendRow([
        date,
        p.customer || '',
        p.contact  || '',
        item.name,
        item.code,
        item.qty,
        item.price,
        lineTotal,
        linePaid,
        lineOwing,
        p.notes || '',
      ]);
    });
  }

  // ── Supply bales ──
  // Cols: Date | Customer | Contact | Item | Code | Qty | Price | Total | Paid | Owing | Notes
  if (groups.supply.length) {
    const ws = ss.getSheetByName(SHEETS.supply);
    groups.supply.forEach((item, idx) => {
      const lineTotal = item.qty * item.price;
      const linePaid  = idx === 0 ? (p.paid || 0) : 0;
      const lineOwing = idx === 0 ? (p.owing || 0) : 0;
      ws.appendRow([
        date,
        p.customer || '',
        p.contact  || '',
        item.name,
        item.code,
        item.qty,
        item.price,
        lineTotal,
        linePaid,
        lineOwing,
        p.notes || '',
      ]);
    });
  }

  // Auto-add to Debtors sheet if owing > 0
  if ((p.owing || 0) > 0) {
    writeDebtor({
      date:     p.date,
      customer: p.customer,
      amount:   p.owing,
      type:     groups.canada.length ? 'Canada' : groups.ghana.length ? 'Ghana' : 'Supply',
      notes:    p.notes,
    });
  }

  return { ok: true, written: (p.items || []).length + ' items' };
}

// ═══════════════════════════════════════════════════════════
//  WRITE EXPENSE
// ═══════════════════════════════════════════════════════════
function writeExpense(p) {
  // Cols: Date | Type | Recipient | Amount | Notes
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const ws  = ss.getSheetByName(SHEETS.expenses);
  const date = new Date(p.date + 'T00:00:00');
  ws.appendRow([date, p.type || '', p.payee || '', p.amount || 0, p.notes || '']);
  return { ok: true };
}

// ═══════════════════════════════════════════════════════════
//  WRITE DEBTOR (new credit entry — row 6+ in Debtors sheet)
//  Headers at row 5: Invoice Date | Customer | Invoice Amount | Type | Balance Due | Status | ...
// ═══════════════════════════════════════════════════════════
function writeDebtor(p) {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const ws   = ss.getSheetByName(SHEETS.debtors);
  const date = new Date(p.date + 'T00:00:00');
  // Balance formula: =C{n} (just the invoice amount since no payments yet)
  const lastRow = ws.getLastRow() + 1;
  ws.appendRow([
    date,
    p.customer || '',
    p.amount   || 0,
    p.type     || 'Canada',
    `=(C${lastRow}-H${lastRow}-J${lastRow}-L${lastRow}-N${lastRow}-P${lastRow})`,
    'Unpaid',
    '', '', '', '', '', '',  // Payment slots 1–3
  ]);
  return { ok: true };
}

// ═══════════════════════════════════════════════════════════
//  LOG PAYMENT (find debtor row, fill next payment slot)
// ═══════════════════════════════════════════════════════════
function writePayment(p) {
  // p = { customer, amount, date }
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const ws   = ss.getSheetByName(SHEETS.debtors);
  const data = ws.getDataRange().getValues();
  const date = new Date(p.date + 'T00:00:00');

  // Find the debtor row (search from row 6 = index 5)
  // Payment columns: G=6,H=7 | I=8,J=9 | K=10,L=11 | M=12,N=13 ...
  const paymentCols = [6,8,10,12,14,16,18,20,22,24,26,28,30,32]; // 0-indexed date cols

  for (let r = 5; r < data.length; r++) {
    const name = String(data[r][1] || '').trim().toLowerCase();
    if (name !== String(p.customer || '').trim().toLowerCase()) continue;
    // Check status — skip if cleared
    if (String(data[r][5] || '').toLowerCase() === 'paid') continue;

    // Find first empty payment slot
    for (let c = 0; c < paymentCols.length; c++) {
      const dateCol = paymentCols[c];
      const amtCol  = dateCol + 1;
      if (!data[r][dateCol] && !data[r][amtCol]) {
        // Write payment date and amount (sheet is 1-indexed, cols 1-indexed)
        ws.getRange(r + 1, dateCol + 1).setValue(date);
        ws.getRange(r + 1, amtCol  + 1).setValue(p.amount);
        // Check if now cleared
        // We'll update status if balance ≤ 0 (formula handles it)
        return { ok: true, row: r + 1 };
      }
    }
    return { ok: false, error: 'No more payment slots for ' + p.customer };
  }

  return { ok: false, error: 'Debtor not found: ' + p.customer };
}

// ═══════════════════════════════════════════════════════════
//  WRITE DEPOSIT
//  Headers at row 5: Deposit Date | Customer | Amount | Type | Total | ...
// ═══════════════════════════════════════════════════════════
function writeDeposit(p) {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const ws   = ss.getSheetByName(SHEETS.deposits);
  const date = new Date(p.date + 'T00:00:00');
  const lastRow = ws.getLastRow() + 1;
  ws.appendRow([
    date,
    p.customer || '',
    p.amount   || 0,
    p.type     || 'Canada',
    `=(C${lastRow}+G${lastRow}+I${lastRow}+K${lastRow})`,
    '', '', '', '', '', '',
  ]);
  return { ok: true };
}

// ═══════════════════════════════════════════════════════════
//  USE DEPOSIT (deduct from deposit — fill next slot with negative)
// ═══════════════════════════════════════════════════════════
function useDeposit(p) {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const ws   = ss.getSheetByName(SHEETS.deposits);
  const data = ws.getDataRange().getValues();
  const date = new Date(p.date + 'T00:00:00');

  // Additional deposit cols (0-indexed): E=4(total,formula), F=5,G=6 | H=7,I=8 | J=9,K=10
  const slotCols = [5, 7, 9, 11, 13];

  for (let r = 5; r < data.length; r++) {
    const name = String(data[r][1] || '').trim().toLowerCase();
    if (name !== String(p.customer || '').trim().toLowerCase()) continue;

    for (let c = 0; c < slotCols.length; c++) {
      const dateCol = slotCols[c];
      const amtCol  = dateCol + 1;
      if (!data[r][dateCol] && !data[r][amtCol]) {
        ws.getRange(r + 1, dateCol + 1).setValue(date);
        ws.getRange(r + 1, amtCol  + 1).setValue(-(p.amount)); // negative = deduction
        return { ok: true };
      }
    }
    return { ok: false, error: 'No more deposit slots for ' + p.customer };
  }

  return { ok: false, error: 'Deposit not found: ' + p.customer };
}

// ═══════════════════════════════════════════════════════════
//  READ ALL — returns live data for the app dashboard
// ═══════════════════════════════════════════════════════════
function readAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = new Date();
  today.setHours(0,0,0,0);

  // ── Sales ──
  const sales = [];
  ['canada','ghana','supply'].forEach(key => {
    const ws   = ss.getSheetByName(SHEETS[key]);
    const rows = ws.getDataRange().getValues();
    rows.slice(1).forEach(r => {
      const d = new Date(r[0]); d.setHours(0,0,0,0);
      sales.push({
        date:     r[0] ? Utilities.formatDate(new Date(r[0]), 'GMT', 'yyyy-MM-dd') : '',
        customer: r[1], contact: r[2], item: r[3], code: r[4],
        qty:      r[5], price:   r[6], total: r[7],
        paid:     r[8], owing:   r[9],
        txType:   key === 'canada' ? r[10] : '',
        notes:    key === 'canada' ? r[11] : r[10],
        sheet:    key,
      });
    });
  });

  // ── Expenses ──
  const expenses = [];
  const expWs = ss.getSheetByName(SHEETS.expenses);
  expWs.getDataRange().getValues().slice(1).forEach(r => {
    expenses.push({
      date: r[0] ? Utilities.formatDate(new Date(r[0]), 'GMT', 'yyyy-MM-dd') : '',
      type: r[1], payee: r[2], amount: r[3], notes: r[4],
    });
  });

  // ── Debtors (data starts row 6 = index 5) ──
  const debtors = [];
  const dbtWs = ss.getSheetByName(SHEETS.debtors);
  dbtWs.getDataRange().getValues().slice(5).forEach(r => {
    if (!r[1]) return;
    debtors.push({
      date:     r[0] ? Utilities.formatDate(new Date(r[0]), 'GMT', 'yyyy-MM-dd') : '',
      customer: r[1], invoiceAmount: r[2], type: r[3],
      balance:  r[4], status: r[5],
    });
  });

  // ── Deposits (data starts row 6 = index 5) ──
  const deposits = [];
  const depWs = ss.getSheetByName(SHEETS.deposits);
  depWs.getDataRange().getValues().slice(5).forEach(r => {
    if (!r[1]) return;
    deposits.push({
      date:      r[0] ? Utilities.formatDate(new Date(r[0]), 'GMT', 'yyyy-MM-dd') : '',
      customer:  r[1], amount: r[2], type: r[3], remaining: r[4],
    });
  });

  return { ok: true, sales, expenses, debtors, deposits };
}
