const express  = require('express');
const cors     = require('cors');
const path     = require('path');
const low      = require('lowdb');
const FileSync = require('lowdb/adapters/FileSync');
const ExcelJS  = require('exceljs');

const adapter = new FileSync(path.join(__dirname, 'data.json'));
const db = low(adapter);
db.defaults({ entries: [], meta: { created: new Date().toISOString() } }).write();

const app = express();
app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

function newId()    { return Date.now() + Math.floor(Math.random() * 1000); }
function todayStr() { return new Date().toISOString().slice(0, 10); }

const INCOME_CATS  = ['Salary','Freelance','Business','Gift','Other'];
const EXPENSE_CATS = ['Food','Rent','Transport','Mobile','Entertainment','Shopping','Health','Savings','Other'];

const CAT_GROUP = { Food:'Needs', Rent:'Needs', Transport:'Needs', Mobile:'Needs', Health:'Needs', Entertainment:'Wants', Shopping:'Wants', Savings:'Savings', Other:'Wants' };

function validate(body, type) {
  const errors = [];
  if (!body.name || !body.name.trim()) errors.push('name is required');
  const amt = parseFloat(body.amount);
  if (isNaN(amt) || amt <= 0) errors.push('amount must be a positive number');
  const cats = type === 'income' ? INCOME_CATS : EXPENSE_CATS;
  if (!body.category || !cats.includes(body.category)) errors.push(`category must be one of: ${cats.join(', ')}`);
  return errors;
}

// ─── CRUD ────────────────────────────────────────────────────────────────────
app.get('/api/entries', (req, res) => {
  let entries = db.get('entries').value();
  const { type, from, to, limit, offset } = req.query;
  if (type && ['income','expense'].includes(type)) entries = entries.filter(e => e.type === type);
  if (from) entries = entries.filter(e => e.date >= from);
  if (to)   entries = entries.filter(e => e.date <= to);
  const total = entries.length;
  const off = parseInt(offset) || 0;
  const lim = parseInt(limit)  || total;
  res.json({ ok: true, total, entries: entries.slice(off, off + lim) });
});

app.get('/api/entries/:id', (req, res) => {
  const entry = db.get('entries').find({ id: parseInt(req.params.id) }).value();
  if (!entry) return res.status(404).json({ ok: false, error: 'Entry not found' });
  res.json({ ok: true, entry });
});

app.post('/api/entries', (req, res) => {
  const { name, amount, category, type, date } = req.body;
  if (!['income','expense'].includes(type)) return res.status(400).json({ ok: false, error: 'type must be income or expense' });
  const errors = validate(req.body, type);
  if (errors.length) return res.status(400).json({ ok: false, errors });
  const entry = { id: newId(), type, name: name.trim(), amount: Math.round(parseFloat(amount)*100)/100, category, date: date || todayStr(), createdAt: new Date().toISOString() };
  db.get('entries').unshift(entry).write();
  res.status(201).json({ ok: true, entry });
});

app.put('/api/entries/:id', (req, res) => {
  const id = parseInt(req.params.id);
  if (!db.get('entries').find({ id }).value()) return res.status(404).json({ ok: false, error: 'Entry not found' });
  const { name, amount, category, date } = req.body;
  const updates = { updatedAt: new Date().toISOString() };
  if (name && name.trim()) updates.name = name.trim();
  if (amount !== undefined) { const amt = parseFloat(amount); if (isNaN(amt)||amt<=0) return res.status(400).json({ok:false,error:'amount must be positive'}); updates.amount = Math.round(amt*100)/100; }
  if (category) updates.category = category;
  if (date)     updates.date = date;
  db.get('entries').find({ id }).assign(updates).write();
  res.json({ ok: true, entry: db.get('entries').find({ id }).value() });
});

app.delete('/api/entries/:id', (req, res) => {
  const id = parseInt(req.params.id);
  if (!db.get('entries').find({ id }).value()) return res.status(404).json({ ok: false, error: 'Entry not found' });
  db.get('entries').remove({ id }).write();
  res.json({ ok: true, deleted: id });
});

app.delete('/api/entries', (req, res) => {
  const count = db.get('entries').size().value();
  db.set('entries', []).write();
  res.json({ ok: true, deleted: count });
});

app.get('/api/summary', (req, res) => {
  let entries = db.get('entries').value();
  const { from, to } = req.query;
  if (from) entries = entries.filter(e => e.date >= from);
  if (to)   entries = entries.filter(e => e.date <= to);
  const income   = entries.filter(e => e.type === 'income');
  const expenses = entries.filter(e => e.type === 'expense');
  const totalIncome   = income.reduce((s,e) => s+e.amount, 0);
  const totalExpenses = expenses.reduce((s,e) => s+e.amount, 0);
  const balance = totalIncome - totalExpenses;
  const byCategory = {};
  expenses.forEach(e => { byCategory[e.category] = (byCategory[e.category]||0)+e.amount; });
  const activeDays = new Set(expenses.map(e=>e.date)).size || 1;
  const byDate = {};
  entries.forEach(e => { if (!byDate[e.date]) byDate[e.date]={income:0,expenses:0}; byDate[e.date][e.type==='income'?'income':'expenses']+=e.amount; });
  res.json({ ok:true, summary:{ totalIncome:Math.round(totalIncome*100)/100, totalExpenses:Math.round(totalExpenses*100)/100, balance:Math.round(balance*100)/100, savingsRate:totalIncome>0?Math.round((balance/totalIncome)*100):0, avgDailySpend:Math.round((totalExpenses/activeDays)*100)/100, incomeCount:income.length, expenseCount:expenses.length, byCategory, timeline:Object.entries(byDate).sort((a,b)=>a[0].localeCompare(b[0])).map(([date,v])=>({date,...v})) } });
});

app.get('/api/health', (req, res) => {
  res.json({ ok:true, status:'running', entries:db.get('entries').size().value(), uptime:Math.round(process.uptime())+'s' });
});

// ─── EXCEL REPORT ────────────────────────────────────────────────────────────
app.get('/api/report', async (req, res) => {
  try {
    const { from, to, title: customTitle } = req.query;
    let entries = db.get('entries').value();
    if (from) entries = entries.filter(e => e.date >= from);
    if (to)   entries = entries.filter(e => e.date <= to);
    entries = [...entries].sort((a,b) => a.date.localeCompare(b.date));

    const income   = entries.filter(e => e.type === 'income');
    const expenses = entries.filter(e => e.type === 'expense');
    const totalInc = income.reduce((s,e)=>s+e.amount,0);
    const totalExp = expenses.reduce((s,e)=>s+e.amount,0);
    const balance  = totalInc - totalExp;
    const savingsRate = totalInc > 0 ? (balance/totalInc)*100 : 0;

    const byCategory = {};
    expenses.forEach(e => { byCategory[e.category]=(byCategory[e.category]||0)+e.amount; });

    const needsTotal   = expenses.filter(e=>CAT_GROUP[e.category]==='Needs').reduce((s,e)=>s+e.amount,0);
    const wantsTotal   = expenses.filter(e=>CAT_GROUP[e.category]==='Wants').reduce((s,e)=>s+e.amount,0);
    const savingsTotal = expenses.filter(e=>e.category==='Savings').reduce((s,e)=>s+e.amount,0);

    // Group entries by month
    const byMonth = {};
    entries.forEach(e => {
      const ym = e.date.slice(0,7);
      if (!byMonth[ym]) byMonth[ym] = { income:[], expenses:[] };
      byMonth[ym][e.type==='income'?'income':'expenses'].push(e);
    });
    const months = Object.keys(byMonth).sort();

    // ── Build workbook ───────────────────────────────────────────────────────
    const wb = new ExcelJS.Workbook();
    wb.creator = 'BudgetFlow';
    wb.created = new Date();

    // ── Color palette ────────────────────────────────────────────────────────
    const C = {
      navy:'1A3A5C', blue:'2563A8', blueLt:'EBF2FB',
      green:'1B7A5E', greenLt:'E6F5F1',
      red:'C0392B',  redLt:'FDECEA',
      amber:'B45309',amberLt:'FEF3C7',
      grayH:'F2F4F7',grayD:'4B5563', white:'FFFFFF', border:'D1D5DB'
    };

    const hFill  = bg  => ({ type:'pattern', pattern:'solid', fgColor:{argb:'FF'+bg} });
    const hFont  = (color='000000',bold=false,sz=11) => ({ name:'Arial', color:{argb:'FF'+color}, bold, size:sz });
    const hAlign = (h='left',v='center',wrap=false) => ({ horizontal:h, vertical:v, wrapText:wrap });
    const hBorder = (color=C.border) => ({ top:{style:'thin',color:{argb:'FF'+color}}, bottom:{style:'thin',color:{argb:'FF'+color}}, left:{style:'thin',color:{argb:'FF'+color}}, right:{style:'thin',color:{argb:'FF'+color}} });
    const RS = '"Rs. "#,##0';
    const RS_NEG = '"Rs. "#,##0;[RED]("Rs. "#,##0)';

    function styleCell(cell, {bg=C.white,fg='000000',bold=false,sz=11,h='left',v='center',wrap=false,fmt=null,border=true,italic=false}={}) {
      cell.fill   = hFill(bg);
      cell.font   = { name:'Arial', color:{argb:'FF'+fg}, bold, size:sz, italic };
      cell.alignment = hAlign(h,v,wrap);
      if (border) cell.border = hBorder();
      if (fmt) cell.numFmt = fmt;
    }

    function hdrCell(cell, val, bg=C.navy, fg=C.white, sz=11, h='center') {
      cell.value = val;
      styleCell(cell,{bg,fg,bold:true,sz,h,border:true});
    }

    // ════════════════════════════════════════════════════════════════════════
    // SHEET 1: SUMMARY DASHBOARD
    // ════════════════════════════════════════════════════════════════════════
    const ws1 = wb.addWorksheet('Summary');
    ws1.views = [{ showGridLines: false }];
    ws1.columns = [
      {key:'a',width:3},{key:'b',width:30},{key:'c',width:18},
      {key:'d',width:18},{key:'e',width:22},{key:'f',width:3}
    ];

    const reportTitle = customTitle || `Budget Report${from||to ? ` (${from||'start'} → ${to||'today'})` : ''}`;
    ws1.getRow(1).height = 6;
    ws1.getRow(2).height = 40;
    ws1.mergeCells('B2:E2');
    const titleCell = ws1.getCell('B2');
    titleCell.value = `💰  BudgetFlow — ${reportTitle}`;
    styleCell(titleCell,{bg:C.navy,fg:C.white,bold:true,sz:16,h:'center'});

    ws1.getRow(3).height = 8;

    // KPI row
    ws1.getRow(4).height = 14;
    ws1.mergeCells('B4:E4');
    hdrCell(ws1.getCell('B4'),'KEY METRICS',C.blue,C.white,11,'center');

    const kpis = [
      ['Total Income',   totalInc,  C.green,  C.greenLt, RS],
      ['Total Expenses', totalExp,  C.red,    C.redLt,   RS],
      ['Net Balance',    balance,   balance>=0?C.green:C.red, balance>=0?C.greenLt:C.redLt, RS_NEG],
      ['Savings Rate',   savingsRate/100, C.navy,  C.blueLt, '0.0%'],
    ];

    ws1.getRow(5).height = 28;
    kpis.forEach(([label, val, fg, bg, fmt], i) => {
      const col = ['B','C','D','E'][i];
      ws1.mergeCells(`${col}5:${col}5`);
      const lc = ws1.getCell(`${col}5`);
      lc.value = label;
      styleCell(lc,{bg,fg,bold:true,sz:10,h:'center'});
    });
    ws1.getRow(6).height = 32;
    kpis.forEach(([label, val, fg, bg, fmt], i) => {
      const col = ['B','C','D','E'][i];
      const vc = ws1.getCell(`${col}6`);
      vc.value = val; vc.numFmt = fmt;
      styleCell(vc,{bg:C.white,fg,bold:true,sz:18,h:'center'});
    });

    ws1.getRow(7).height = 10;

    // 50/30/20 rule summary
    ws1.getRow(8).height = 24;
    ws1.mergeCells('B8:E8');
    hdrCell(ws1.getCell('B8'),'50 / 30 / 20 RULE BREAKDOWN',C.navy,C.white,11,'center');

    const rule = [
      ['🏠  Needs (target ≤ 50%)',   needsTotal,   C.blue,  C.blueLt,  totalInc>0?needsTotal/totalInc:0],
      ['🎯  Wants (target ≤ 30%)',   wantsTotal,   C.amber, C.amberLt, totalInc>0?wantsTotal/totalInc:0],
      ['💰  Savings (target ≥ 20%)', savingsTotal, C.green, C.greenLt, totalInc>0?savingsTotal/totalInc:0],
    ];
    ['Category','Amount (Rs.)','% of Income','Status'].forEach((h,i) => {
      ws1.getRow(9).height = 22;
      const col = ['B','C','D','E'][i];
      hdrCell(ws1.getCell(`${col}9`), h, C.grayD, C.white, 10, 'center');
    });
    rule.forEach(([label, amt, fg, bg, pct], i) => {
      const targets = [0.50, 0.30, 0.20];
      const ops     = ['<=','<=','>='];
      const ok = ops[i] === '<=' ? pct <= targets[i] : pct >= targets[i];
      const r = 10+i; ws1.getRow(r).height = 22;
      const lc = ws1.getCell(`B${r}`); lc.value = label; styleCell(lc,{bg,fg,bold:true});
      const ac = ws1.getCell(`C${r}`); ac.value = amt;   ac.numFmt = RS; styleCell(ac,{bg,h:'center'});
      const pc = ws1.getCell(`D${r}`); pc.value = pct;   pc.numFmt = '0.0%'; styleCell(pc,{bg,h:'center'});
      const sc = ws1.getCell(`E${r}`); sc.value = ok ? '✅ On track' : '⚠️ Needs attention';
      styleCell(sc,{bg:ok?C.greenLt:C.amberLt,fg:ok?C.green:C.amber,bold:true,h:'center'});
    });

    ws1.getRow(13).height = 10;

    // Spending by category
    ws1.getRow(14).height = 24;
    ws1.mergeCells('B14:E14');
    hdrCell(ws1.getCell('B14'),'SPENDING BY CATEGORY',C.navy,C.white,11,'center');
    ['Category','Group','Amount (Rs.)','% of Expenses'].forEach((h,i) => {
      ws1.getRow(15).height = 22;
      hdrCell(ws1.getCell(['B','C','D','E'][i]+'15'), h, C.grayD, C.white, 10, 'center');
    });
    const sortedCats = Object.entries(byCategory).sort((a,b)=>b[1]-a[1]);
    sortedCats.forEach(([cat,amt],i) => {
      const r = 16+i; ws1.getRow(r).height = 20;
      const grp = CAT_GROUP[cat]||'Other';
      const grpColors = {Needs:[C.blue,C.blueLt],Wants:[C.amber,C.amberLt],Savings:[C.green,C.greenLt]};
      const [fg,bg] = grpColors[grp]||[C.grayD,C.grayH];
      const lc=ws1.getCell(`B${r}`); lc.value=cat; styleCell(lc,{bg:i%2===0?C.white:C.grayH,fg});
      const gc=ws1.getCell(`C${r}`); gc.value=grp; styleCell(gc,{bg:i%2===0?C.white:C.grayH,fg,bold:true,h:'center'});
      const ac=ws1.getCell(`D${r}`); ac.value=amt; ac.numFmt=RS; styleCell(ac,{bg:i%2===0?C.white:C.grayH,h:'center'});
      const pc=ws1.getCell(`E${r}`); pc.value=totalExp>0?amt/totalExp:0; pc.numFmt='0.0%'; styleCell(pc,{bg:i%2===0?C.white:C.grayH,h:'center'});
    });

    const afterCats = 16 + sortedCats.length;
    ws1.getRow(afterCats).height = 10;

    // Report info footer
    ws1.getRow(afterCats+1).height = 22;
    ws1.mergeCells(`B${afterCats+1}:E${afterCats+1}`);
    const fc = ws1.getCell(`B${afterCats+1}`);
    fc.value = `Generated by BudgetFlow on ${new Date().toLocaleDateString('en-IN',{dateStyle:'long'})}  |  Period: ${from||'All time'} → ${to||'Today'}  |  ${entries.length} entries`;
    styleCell(fc,{bg:C.grayH,fg:C.grayD,italic:true,sz:10,h:'center',border:true});

    // ════════════════════════════════════════════════════════════════════════
    // SHEET 2+: ONE SHEET PER MONTH
    // ════════════════════════════════════════════════════════════════════════
    const MONTH_NAMES = ['January','February','March','April','May','June','July','August','September','October','November','December'];

    months.forEach(ym => {
      const [year, mon] = ym.split('-');
      const monthName = MONTH_NAMES[parseInt(mon)-1];
      const ws = wb.addWorksheet(`${monthName} ${year}`);
      ws.views = [{ showGridLines: false }];
      ws.columns = [
        {key:'a',width:3},{key:'b',width:10},{key:'c',width:26},
        {key:'d',width:16},{key:'e',width:16},{key:'f',width:18},{key:'g',width:3}
      ];

      const mData   = byMonth[ym];
      const mInc    = mData.income.reduce((s,e)=>s+e.amount,0);
      const mExp    = mData.expenses.reduce((s,e)=>s+e.amount,0);
      const mBal    = mInc - mExp;
      const mSavPct = mInc > 0 ? mBal/mInc : 0;

      ws.getRow(1).height = 6;
      ws.getRow(2).height = 36;
      ws.mergeCells('B2:F2');
      const mc = ws.getCell('B2');
      mc.value = `💰  ${monthName} ${year} — Budget Report`;
      styleCell(mc,{bg:C.navy,fg:C.white,bold:true,sz:15,h:'center'});

      ws.getRow(3).height = 8;

      // Month KPIs
      const mkpis = [
        ['Income',mInc,C.green,C.greenLt,RS],['Expenses',mExp,C.red,C.redLt,RS],
        ['Balance',mBal,mBal>=0?C.green:C.red,mBal>=0?C.greenLt:C.redLt,RS_NEG],
        ['Savings Rate',mSavPct,C.navy,C.blueLt,'0.0%']
      ];
      ws.getRow(4).height = 22;
      mkpis.forEach(([label,,fg,bg],i)=>{
        const c=ws.getCell(['B','C','D','E','F'][i]+'4');
        c.value=label; styleCell(c,{bg,fg,bold:true,sz:10,h:'center'});
      });
      ws.getRow(5).height = 30;
      mkpis.forEach(([,val,fg,bg,fmt],i)=>{
        const c=ws.getCell(['B','C','D','E','F'][i]+'5');
        c.value=val; c.numFmt=fmt; styleCell(c,{bg:C.white,fg,bold:true,sz:16,h:'center'});
      });
      ws.getRow(6).height = 10;

      // Income table
      ws.getRow(7).height = 24;
      ws.mergeCells('B7:F7');
      hdrCell(ws.getCell('B7'),'📥  INCOME',C.green,C.white,11,'left');

      ws.getRow(8).height = 20;
      ['#','Description','Category','Date','Amount (Rs.)'].forEach((h,i)=>{
        hdrCell(ws.getCell(['B','C','D','E','F'][i]+'8'),h,C.grayD,C.white,10,'center');
      });

      mData.income.forEach((e,i)=>{
        const r=9+i; ws.getRow(r).height=20;
        const bg=i%2===0?C.white:C.greenLt;
        const nc=ws.getCell(`B${r}`); nc.value=i+1; styleCell(nc,{bg,h:'center',sz:10,fg:C.grayD});
        const dc=ws.getCell(`C${r}`); dc.value=e.name; styleCell(dc,{bg});
        const cc=ws.getCell(`D${r}`); cc.value=e.category; styleCell(cc,{bg,h:'center',fg:C.green,bold:true,sz:10});
        const dtc=ws.getCell(`E${r}`); dtc.value=e.date; styleCell(dtc,{bg,h:'center',sz:10,fg:C.grayD});
        const ac=ws.getCell(`F${r}`); ac.value=e.amount; ac.numFmt=RS; styleCell(ac,{bg,h:'center',fg:'0000FF'});
      });

      const incEnd = 9+mData.income.length;
      ws.getRow(incEnd).height=22;
      ws.mergeCells(`B${incEnd}:E${incEnd}`);
      const itc=ws.getCell(`B${incEnd}`); itc.value='TOTAL INCOME'; styleCell(itc,{bg:C.green,fg:C.white,bold:true,h:'left'});
      const itv=ws.getCell(`F${incEnd}`); itv.value=mInc; itv.numFmt=RS; styleCell(itv,{bg:C.green,fg:C.white,bold:true,h:'center'});

      ws.getRow(incEnd+1).height=10;

      // Expense table
      const expStart=incEnd+2;
      ws.getRow(expStart).height=24;
      ws.mergeCells(`B${expStart}:F${expStart}`);
      hdrCell(ws.getCell(`B${expStart}`),'📤  EXPENSES',C.red,C.white,11,'left');

      ws.getRow(expStart+1).height=20;
      ['#','Description','Category','Date','Amount (Rs.)'].forEach((h,i)=>{
        hdrCell(ws.getCell(['B','C','D','E','F'][i]+`${expStart+1}`),h,C.grayD,C.white,10,'center');
      });

      const grpColors={Needs:[C.blue,C.blueLt],Wants:[C.amber,C.amberLt],Savings:[C.green,C.greenLt]};
      mData.expenses.forEach((e,i)=>{
        const r=expStart+2+i; ws.getRow(r).height=20;
        const grp=CAT_GROUP[e.category]||'Wants';
        const [fg,bg]=grpColors[grp]||[C.grayD,C.grayH];
        const bg2=i%2===0?C.white:bg;
        const nc=ws.getCell(`B${r}`); nc.value=i+1; styleCell(nc,{bg:bg2,h:'center',sz:10,fg:C.grayD});
        const dc=ws.getCell(`C${r}`); dc.value=e.name; styleCell(dc,{bg:bg2});
        const cc=ws.getCell(`D${r}`); cc.value=e.category; styleCell(cc,{bg:bg2,h:'center',fg,bold:true,sz:10});
        const dtc=ws.getCell(`E${r}`); dtc.value=e.date; styleCell(dtc,{bg:bg2,h:'center',sz:10,fg:C.grayD});
        const ac=ws.getCell(`F${r}`); ac.value=e.amount; ac.numFmt=RS; styleCell(ac,{bg:bg2,h:'center',fg:'0000FF'});
      });

      const expEnd=expStart+2+mData.expenses.length;
      ws.getRow(expEnd).height=22;
      ws.mergeCells(`B${expEnd}:E${expEnd}`);
      const etc=ws.getCell(`B${expEnd}`); etc.value='TOTAL EXPENSES'; styleCell(etc,{bg:C.red,fg:C.white,bold:true,h:'left'});
      const etv=ws.getCell(`F${expEnd}`); etv.value=mExp; etv.numFmt=RS; styleCell(etv,{bg:C.red,fg:C.white,bold:true,h:'center'});

      ws.getRow(expEnd+1).height=10;

      // Month 50/30/20
      const sumStart=expEnd+2;
      ws.getRow(sumStart).height=24;
      ws.mergeCells(`B${sumStart}:F${sumStart}`);
      hdrCell(ws.getCell(`B${sumStart}`),'📊  MONTHLY SUMMARY & 50/30/20 RULE',C.navy,C.white,11,'center');

      const mNeeds  =mData.expenses.filter(e=>CAT_GROUP[e.category]==='Needs').reduce((s,e)=>s+e.amount,0);
      const mWants  =mData.expenses.filter(e=>CAT_GROUP[e.category]==='Wants').reduce((s,e)=>s+e.amount,0);
      const mSavings=mData.expenses.filter(e=>e.category==='Savings').reduce((s,e)=>s+e.amount,0);

      const sumRows=[
        ['Net Balance',mBal,RS_NEG,mBal>=0?C.green:C.red,mBal>=0?C.greenLt:C.redLt,''],
        ['Savings Rate',mSavPct,'0.0%',C.navy,C.blueLt,'Target: ≥ 20%'],
        ['🏠 Needs',mNeeds,RS,C.blue,C.blueLt,mInc>0?`${(mNeeds/mInc*100).toFixed(1)}% of income (target ≤50%)`:''],
        ['🎯 Wants',mWants,RS,C.amber,C.amberLt,mInc>0?`${(mWants/mInc*100).toFixed(1)}% of income (target ≤30%)`:''],
        ['💰 Savings',mSavings,RS,C.green,C.greenLt,mInc>0?`${(mSavings/mInc*100).toFixed(1)}% of income (target ≥20%)`:''],
      ];
      sumRows.forEach(([label,val,fmt,fg,bg,note],i)=>{
        const r=sumStart+1+i; ws.getRow(r).height=22;
        ws.mergeCells(`B${r}:C${r}`);
        const lc=ws.getCell(`B${r}`); lc.value=label; styleCell(lc,{bg,fg,bold:true});
        const vc=ws.getCell(`D${r}`); vc.value=val; vc.numFmt=fmt; styleCell(vc,{bg,fg,bold:true,h:'center'});
        ws.mergeCells(`E${r}:F${r}`);
        const nc=ws.getCell(`E${r}`); nc.value=note; styleCell(nc,{bg:C.grayH,fg:C.grayD,italic:true,sz:10});
      });
    });

    // ════════════════════════════════════════════════════════════════════════
    // SHEET: ALL TRANSACTIONS
    // ════════════════════════════════════════════════════════════════════════
    const wsT = wb.addWorksheet('All Transactions');
    wsT.views = [{ showGridLines: false }];
    wsT.columns = [
      {key:'a',width:3},{key:'b',width:8},{key:'c',width:26},
      {key:'d',width:12},{key:'e',width:14},{key:'f',width:13},{key:'g',width:3}
    ];
    wsT.getRow(1).height=6;
    wsT.getRow(2).height=34;
    wsT.mergeCells('B2:F2');
    const ttc=wsT.getCell('B2'); ttc.value='📋  All Transactions — '+reportTitle;
    styleCell(ttc,{bg:C.navy,fg:C.white,bold:true,sz:14,h:'center'});
    wsT.getRow(3).height=8;
    wsT.getRow(4).height=22;
    ['#','Description','Type','Category','Date','Amount (Rs.)'].forEach((h,i)=>{
      hdrCell(wsT.getCell(['B','C','D','E','F','G'][i]+'4'),h,C.navy,C.white,10,'center');
    });
    entries.forEach((e,i)=>{
      const r=5+i; wsT.getRow(r).height=20;
      const isInc=e.type==='income';
      const bg=i%2===0?C.white:C.grayH;
      const nc=wsT.getCell(`B${r}`); nc.value=i+1; styleCell(nc,{bg,h:'center',sz:10,fg:C.grayD});
      const dc=wsT.getCell(`C${r}`); dc.value=e.name; styleCell(dc,{bg});
      const tc=wsT.getCell(`D${r}`); tc.value=e.type; styleCell(tc,{bg,fg:isInc?C.green:C.red,bold:true,h:'center',sz:10});
      const cc=wsT.getCell(`E${r}`); cc.value=e.category; styleCell(cc,{bg,h:'center',sz:10});
      const dtc=wsT.getCell(`F${r}`); dtc.value=e.date; styleCell(dtc,{bg,h:'center',sz:10,fg:C.grayD});
      const ac=wsT.getCell(`G${r}`); ac.value=isInc?e.amount:-e.amount; ac.numFmt=RS_NEG;
      styleCell(ac,{bg,fg:isInc?C.green:C.red,bold:true,h:'center'});
    });
    const tr=5+entries.length; wsT.getRow(tr).height=24;
    wsT.mergeCells(`B${tr}:E${tr}`);
    const stc=wsT.getCell(`B${tr}`); stc.value=`${entries.length} entries total`; styleCell(stc,{bg:C.navy,fg:C.white,bold:true,h:'center'});
    const svc=wsT.getCell(`G${tr}`); svc.value=balance; svc.numFmt=RS_NEG;
    styleCell(svc,{bg:balance>=0?C.green:C.red,fg:C.white,bold:true,h:'center'});

    // ── Send file ─────────────────────────────────────────────────────────────
    const filename = `BudgetFlow_Report_${from||'all'}_to_${to||'today'}.xlsx`.replace(/[^a-z0-9_\-.]/gi,'_');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    await wb.xlsx.write(res);
    res.end();
  } catch(err) {
    console.error('Report error:', err);
    res.status(500).json({ ok:false, error:'Failed to generate report: '+err.message });
  }
});

app.get('/{*path}', (req, res) => res.sendFile(path.join(__dirname, 'public', 'index.html')));

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`\n  BudgetFlow running at http://localhost:${PORT}`);
  console.log(`  Report: GET /api/report?from=YYYY-MM-DD&to=YYYY-MM-DD\n`);
});
