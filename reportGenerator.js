const ExcelJS = require('exceljs');

// ── Palette ──────────────────────────────────────────────────────────────────
const C = {
  navy:      '1A3A5C', navyT:    'FF1A3A5C',
  blue:      '2563A8', blueL:    'FFEBF2FB',
  green:     '1B7A5E', greenL:   'FFE6F5F1',
  red:       'C0392B', redL:     'FFFDECEA',
  amber:     'B45309', amberL:   'FFFEF3C7',
  grayH:     'F2F4F7', grayD:    '4B5563',
  white:     'FFFFFFFF', whitePlain: 'FFFFFF',
  border:    'D1D5DB',
};

const INCOME_CATS  = ['Salary','Freelance','Business','Gift','Other'];
const EXPENSE_CATS = ['Food','Rent','Transport','Mobile','Entertainment','Shopping','Health','Savings','Other'];
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];

function argb(hex) {
  // Ensure ARGB format (8 chars)
  return hex.length === 6 ? 'FF' + hex : hex;
}

function applyHeader(cell, text, bgHex, fgHex = 'FFFFFF', bold = true, size = 11) {
  cell.value = text;
  cell.font  = { name: 'Arial', bold, size, color: { argb: argb(fgHex) } };
  cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(bgHex) } };
  cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  cell.border = {
    top:    { style: 'thin', color: { argb: 'FFD1D5DB' } },
    bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    left:   { style: 'thin', color: { argb: 'FFD1D5DB' } },
    right:  { style: 'thin', color: { argb: 'FFD1D5DB' } },
  };
}

function applyData(cell, value, bgHex, opts = {}) {
  const { fg = '000000', bold = false, size = 11, fmt = null, align = 'left', italic = false, blue = false } = opts;
  cell.value = value;
  cell.font  = { name: 'Arial', bold, size, italic, color: { argb: blue ? 'FF0000FF' : argb(fg) } };
  cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(bgHex) } };
  cell.alignment = { horizontal: align, vertical: 'middle', wrapText: true };
  cell.border = {
    top:    { style: 'thin', color: { argb: 'FFD1D5DB' } },
    bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
    left:   { style: 'thin', color: { argb: 'FFD1D5DB' } },
    right:  { style: 'thin', color: { argb: 'FFD1D5DB' } },
  };
  if (fmt) cell.numFmt = fmt;
}

function RS(val)  { return { value: val, numFmt: '"Rs. "#,##0' }; }
function PCT(val) { return { value: val, numFmt: '0.0%' }; }

// ── Merge helper ─────────────────────────────────────────────────────────────
function mergeRow(ws, row, startCol, endCol, text, bgHex, opts = {}) {
  ws.mergeCells(row, startCol, row, endCol);
  const cell = ws.getCell(row, startCol);
  applyHeader(cell, text, bgHex, opts.fg || 'FFFFFF', opts.bold !== false, opts.size || 11);
  if (opts.align) cell.alignment.horizontal = opts.align;
}

// ══════════════════════════════════════════════════════════════════════════════
// BUILD MONTH SHEET
// ══════════════════════════════════════════════════════════════════════════════
function buildMonthSheet(wb, monthName, entries) {
  const ws = wb.addWorksheet(monthName, { views: [{ showGridLines: false }] });

  ws.getColumn(1).width = 2;
  ws.getColumn(2).width = 28;
  ws.getColumn(3).width = 16;
  ws.getColumn(4).width = 16;
  ws.getColumn(5).width = 16;
  ws.getColumn(6).width = 2;

  // Title
  ws.getRow(1).height = 6;
  ws.getRow(2).height = 38;
  mergeRow(ws, 2, 2, 5, `💰  BudgetFlow — ${monthName} Report`, C.navy, { size: 15 });
  ws.getRow(3).height = 8;

  // ── INCOME ──────────────────────────────────────────────────────────────────
  ws.getRow(4).height = 26;
  applyHeader(ws.getCell(4, 2), '📥  Income Source', C.green, 'FFFFFF', true, 11);
  ws.mergeCells(4, 2, 4, 3);
  applyHeader(ws.getCell(4, 4), 'Amount (Rs.)', C.green);
  applyHeader(ws.getCell(4, 5), 'Category', C.green);

  const incomeEntries = entries.filter(e => e.type === 'income');
  let r = 5;
  incomeEntries.forEach((e, i) => {
    ws.getRow(r).height = 22;
    const bg = i % 2 === 0 ? C.whitePlain : 'F2F4F7';
    ws.mergeCells(r, 2, r, 3);
    applyData(ws.getCell(r, 2), e.name, bg);
    applyData(ws.getCell(r, 4), e.amount, bg, { align: 'center', fmt: '"Rs. "#,##0' });
    applyData(ws.getCell(r, 5), e.category, bg, { align: 'center', fg: C.grayD, italic: true });
    r++;
  });

  if (incomeEntries.length === 0) {
    ws.getRow(r).height = 22;
    ws.mergeCells(r, 2, r, 5);
    applyData(ws.getCell(r, 2), 'No income recorded this period', 'F2F4F7', { fg: C.grayD, italic: true, align: 'center' });
    r++;
  }

  // Income total
  ws.getRow(r).height = 26;
  ws.mergeCells(r, 2, r, 3);
  const totalInc = incomeEntries.reduce((s, e) => s + e.amount, 0);
  applyData(ws.getCell(r, 2), 'TOTAL INCOME', C.green, { fg: 'FFFFFF', bold: true, align: 'left' });
  applyData(ws.getCell(r, 4), totalInc, C.green, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '"Rs. "#,##0' });
  applyData(ws.getCell(r, 5), '', C.green, { fg: 'FFFFFF' });
  const totalIncRow = r;
  r += 2;

  // ── EXPENSES ─────────────────────────────────────────────────────────────────
  ws.getRow(r - 1).height = 8;
  ws.getRow(r).height = 26;
  applyHeader(ws.getCell(r, 2), '📤  Expense', C.red);
  ws.mergeCells(r, 2, r, 3);
  applyHeader(ws.getCell(r, 4), 'Amount (Rs.)', C.red);
  applyHeader(ws.getCell(r, 5), 'Category', C.red);
  r++;

  const expEntries = entries.filter(e => e.type === 'expense');
  const secColors = { Food: C.blueL, Rent: C.blueL, Transport: C.blueL, Mobile: C.blueL, Health: C.blueL,
                      Entertainment: C.amberL, Shopping: C.amberL,
                      Savings: C.greenL };

  expEntries.forEach((e, i) => {
    ws.getRow(r).height = 22;
    const bg = secColors[e.category] || 'F2F4F7';
    ws.mergeCells(r, 2, r, 3);
    applyData(ws.getCell(r, 2), e.name, bg);
    applyData(ws.getCell(r, 4), e.amount, bg, { align: 'center', fmt: '"Rs. "#,##0' });
    applyData(ws.getCell(r, 5), e.category, bg, { align: 'center', fg: C.grayD, italic: true });
    r++;
  });

  if (expEntries.length === 0) {
    ws.getRow(r).height = 22;
    ws.mergeCells(r, 2, r, 5);
    applyData(ws.getCell(r, 2), 'No expenses recorded this period', 'F2F4F7', { fg: C.grayD, italic: true, align: 'center' });
    r++;
  }

  // Category subtotals
  const catTotals = {};
  expEntries.forEach(e => { catTotals[e.category] = (catTotals[e.category] || 0) + e.amount; });
  const totalExp = expEntries.reduce((s, e) => s + e.amount, 0);

  r++;
  ws.getRow(r).height = 8;
  r++;

  // Needs / Wants / Savings subtotals
  const needsCats = ['Food','Rent','Transport','Mobile','Health','Other'];
  const wantsCats = ['Entertainment','Shopping'];
  const savingsCats = ['Savings'];

  const needsTotal   = expEntries.filter(e => needsCats.includes(e.category)).reduce((s,e)=>s+e.amount,0);
  const wantsTotal   = expEntries.filter(e => wantsCats.includes(e.category)).reduce((s,e)=>s+e.amount,0);
  const savingsTotal = expEntries.filter(e => savingsCats.includes(e.category)).reduce((s,e)=>s+e.amount,0);

  const subs = [
    ['Needs subtotal',   needsTotal,   C.blue,  C.blueL],
    ['Wants subtotal',   wantsTotal,   C.amber, C.amberL],
    ['Savings subtotal', savingsTotal, C.green, C.greenL],
  ];
  subs.forEach(([label, val, color, bg]) => {
    ws.getRow(r).height = 22;
    ws.mergeCells(r, 2, r, 3);
    applyData(ws.getCell(r, 2), label, bg, { fg: color, bold: true });
    applyData(ws.getCell(r, 4), val, bg, { fg: color, bold: true, align: 'center', fmt: '"Rs. "#,##0' });
    applyData(ws.getCell(r, 5), '', bg);
    r++;
  });

  // Total expenses
  ws.getRow(r).height = 26;
  ws.mergeCells(r, 2, r, 3);
  applyData(ws.getCell(r, 2), 'TOTAL EXPENSES', C.red, { fg: 'FFFFFF', bold: true });
  applyData(ws.getCell(r, 4), totalExp, C.red, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '"Rs. "#,##0' });
  applyData(ws.getCell(r, 5), '', C.red, { fg: 'FFFFFF' });
  r += 2;

  // ── SUMMARY BOX ──────────────────────────────────────────────────────────────
  ws.getRow(r - 1).height = 8;
  ws.getRow(r).height = 26;
  mergeRow(ws, r, 2, 5, '📊  MONTHLY SUMMARY', C.navy);
  r++;

  const balance = totalInc - totalExp;
  const savRate = totalInc > 0 ? balance / totalInc : 0;

  const summaryRows = [
    ['Total Income',      totalInc,   C.green, C.greenL, '"Rs. "#,##0',  ''],
    ['Total Expenses',    totalExp,   C.red,   C.redL,   '"Rs. "#,##0',  ''],
    ['Net Balance',       balance,    C.navy,  C.blueL,  '"Rs. "#,##0',  balance >= 0 ? '✅ Surplus' : '⚠️ Deficit'],
    ['Savings Rate',      savRate,    C.green, C.greenL, '0.0%',         savRate >= 0.2 ? '✅ Target met (≥20%)' : '⚠️ Below 20% target'],
    ['Needs',             needsTotal, C.blue,  C.blueL,  '"Rs. "#,##0',  `${totalInc>0?Math.round(needsTotal/totalInc*100):0}% of income (target ≤50%)`],
    ['Wants',             wantsTotal, C.amber, C.amberL, '"Rs. "#,##0',  `${totalInc>0?Math.round(wantsTotal/totalInc*100):0}% of income (target ≤30%)`],
    ['Savings',           savingsTotal,C.green,C.greenL, '"Rs. "#,##0',  `${totalInc>0?Math.round(savingsTotal/totalInc*100):0}% of income (target ≥20%)`],
  ];

  summaryRows.forEach(([label, val, color, bg, fmt, note], i) => {
    ws.getRow(r).height = 24;
    const rowBg = i % 2 === 0 ? bg : C.whitePlain;
    ws.mergeCells(r, 2, r, 3);
    applyData(ws.getCell(r, 2), label, rowBg, { fg: color, bold: true });
    applyData(ws.getCell(r, 4), val, rowBg, { fg: color, bold: true, align: 'center', fmt });
    applyData(ws.getCell(r, 5), note, rowBg, { fg: C.grayD, italic: true, size: 10 });
    r++;
  });

  // Footer
  r++;
  ws.getRow(r).height = 26;
  ws.mergeCells(r, 2, r, 5);
  applyData(ws.getCell(r, 2), `Report generated on ${new Date().toLocaleDateString('en-IN', {dateStyle:'long'})} · BudgetFlow`, C.grayH, { fg: C.grayD, italic: true, align: 'center', size: 10 });

  return { totalInc, totalExp, balance, savRate, needsTotal, wantsTotal, savingsTotal };
}

// ══════════════════════════════════════════════════════════════════════════════
// MAIN EXPORT
// ══════════════════════════════════════════════════════════════════════════════
async function generateReport(entries, { from, to, label }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'BudgetFlow';
  wb.created = new Date();

  // ── Group entries by month ───────────────────────────────────────────────
  const byMonth = {};
  entries.forEach(e => {
    const d = new Date(e.date);
    const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
    const name = `${MONTHS[d.getMonth()]} ${d.getFullYear()}`;
    if (!byMonth[key]) byMonth[key] = { name, entries: [] };
    byMonth[key].entries.push(e);
  });

  const sortedMonths = Object.keys(byMonth).sort();
  const monthStats = [];

  // Build one sheet per month
  sortedMonths.forEach(key => {
    const { name, entries: me } = byMonth[key];
    const stats = buildMonthSheet(wb, name, me);
    monthStats.push({ name, ...stats });
  });

  if (monthStats.length === 0) {
    // No data — single info sheet
    const ws = wb.addWorksheet('Report', { views: [{ showGridLines: false }] });
    ws.getColumn(1).width = 40;
    ws.getRow(2).height = 40;
    ws.mergeCells('A2:D2');
    applyData(ws.getCell('A2'), `No entries found for the selected period (${from} to ${to})`, 'F2F4F7', { align: 'center', italic: true, fg: C.grayD });
    return wb;
  }

  // ── SUMMARY SHEET (inserted first) ────────────────────────────────────────
  const ws = wb.insertWorksheet(0, 'Summary', { views: [{ showGridLines: false }] });

  ws.getColumn(1).width = 2;
  ws.getColumn(2).width = 22;
  ws.getColumn(3).width = 16;
  ws.getColumn(4).width = 16;
  ws.getColumn(5).width = 16;
  ws.getColumn(6).width = 16;
  ws.getColumn(7).width = 16;
  ws.getColumn(8).width = 2;

  // Title
  ws.getRow(1).height = 6;
  ws.getRow(2).height = 40;
  const colCount = 6;
  ws.mergeCells(2, 2, 2, colCount + 1);
  applyHeader(ws.getCell(2, 2), `💰  BudgetFlow — ${label}`, C.navy, 'FFFFFF', true, 16);
  const subLabel = `${from}  →  ${to}   ·   ${monthStats.length} month${monthStats.length !== 1 ? 's' : ''}   ·   Generated ${new Date().toLocaleDateString('en-IN', { dateStyle: 'long' })}`;
  ws.getRow(3).height = 22;
  ws.mergeCells(3, 2, 3, colCount + 1);
  applyData(ws.getCell(3, 2), subLabel, C.blueL.replace('FF',''), { fg: C.blue, align: 'center', italic: true, size: 11 });
  ws.getRow(4).height = 8;

  // Summary table header
  ws.getRow(5).height = 26;
  ['Month', 'Income', 'Expenses', 'Balance', 'Savings Rate', 'Needs'].forEach((h, i) => {
    applyHeader(ws.getCell(5, 2 + i), h, C.navy);
  });

  // Data rows
  let totalInc = 0, totalExp = 0, totalNeeds = 0, totalWants = 0, totalSavings = 0;
  monthStats.forEach((m, i) => {
    const r = 6 + i;
    ws.getRow(r).height = 24;
    const bg = i % 2 === 0 ? C.whitePlain : 'F2F4F7';
    const balColor = m.balance >= 0 ? C.green : C.red;
    applyData(ws.getCell(r, 2), m.name, bg, { bold: true });
    applyData(ws.getCell(r, 3), m.totalInc, bg, { fg: C.green, align: 'center', fmt: '"Rs. "#,##0' });
    applyData(ws.getCell(r, 4), m.totalExp, bg, { fg: C.red, align: 'center', fmt: '"Rs. "#,##0' });
    applyData(ws.getCell(r, 5), m.balance, bg, { fg: balColor, bold: true, align: 'center', fmt: '"Rs. "#,##0' });
    applyData(ws.getCell(r, 6), m.savRate, bg, { fg: m.savRate >= 0.2 ? C.green : C.amber, align: 'center', fmt: '0.0%' });
    applyData(ws.getCell(r, 7), m.needsTotal, bg, { fg: C.blue, align: 'center', fmt: '"Rs. "#,##0' });
    totalInc += m.totalInc; totalExp += m.totalExp;
    totalNeeds += m.needsTotal; totalWants += m.wantsTotal; totalSavings += m.savingsTotal;
  });

  // Totals row
  const tr = 6 + monthStats.length;
  ws.getRow(tr).height = 28;
  applyData(ws.getCell(tr, 2), 'TOTAL', C.navy, { fg: 'FFFFFF', bold: true });
  applyData(ws.getCell(tr, 3), totalInc, C.green, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '"Rs. "#,##0' });
  applyData(ws.getCell(tr, 4), totalExp, C.red, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '"Rs. "#,##0' });
  const totalBal = totalInc - totalExp;
  applyData(ws.getCell(tr, 5), totalBal, totalBal >= 0 ? C.green : C.red, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '"Rs. "#,##0' });
  const avgSavRate = totalInc > 0 ? totalBal / totalInc : 0;
  applyData(ws.getCell(tr, 6), avgSavRate, C.navy, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '0.0%' });
  applyData(ws.getCell(tr, 7), totalNeeds, C.blue, { fg: 'FFFFFF', bold: true, align: 'center', fmt: '"Rs. "#,##0' });

  // Quick insights
  const ir = tr + 2;
  ws.getRow(ir - 1).height = 10;
  ws.getRow(ir).height = 26;
  ws.mergeCells(ir, 2, ir, 7);
  applyHeader(ws.getCell(ir, 2), '📊  Key Insights', C.navy, 'FFFFFF', true, 13);

  const insights = [];
  if (avgSavRate >= 0.2) insights.push(`✅ Saving ${(avgSavRate * 100).toFixed(1)}% on average — above the 20% target.`);
  else insights.push(`⚠️ Saving only ${(avgSavRate * 100).toFixed(1)}% on average — try to reach 20%.`);
  if (totalInc > 0) {
    const needsPct = totalNeeds / totalInc;
    const wantsPct = totalWants / totalInc;
    if (needsPct <= 0.5) insights.push(`✅ Needs at ${(needsPct*100).toFixed(1)}% of income — within the 50% limit.`);
    else insights.push(`⚠️ Needs at ${(needsPct*100).toFixed(1)}% of income — over the 50% target.`);
    if (wantsPct <= 0.3) insights.push(`✅ Wants at ${(wantsPct*100).toFixed(1)}% of income — within the 30% limit.`);
    else insights.push(`⚠️ Wants at ${(wantsPct*100).toFixed(1)}% of income — over the 30% limit.`);
  }
  insights.push(`📅 Best month: ${monthStats.sort((a,b)=>b.balance-a.balance)[0]?.name || '—'} (highest balance)`);

  const insightColors = [C.greenL, C.blueL, C.amberL, C.greenL];
  insights.forEach((text, i) => {
    const row = ir + 1 + i;
    ws.getRow(row).height = 24;
    ws.mergeCells(row, 2, row, 7);
    const bg = insightColors[i % insightColors.length].replace('FF','');
    applyData(ws.getCell(row, 2), text, bg, { fg: C.grayD, size: 11 });
  });

  return wb;
}

module.exports = { generateReport };
