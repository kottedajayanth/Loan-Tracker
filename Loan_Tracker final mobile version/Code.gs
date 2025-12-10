/**
 * LOAN TRACKING SYSTEM - BACKEND (complete)
 * Owner: Arjun Jayanth / Jayanth
 * Tech: Google Apps Script
 *
 * NOTES:
 * - Deploy as Web App: "Execute as: Me" and "Who has access: Anyone (even anonymous)" for testing.
 * - CORS: Google Apps Script doesn't allow setting arbitrary CORS headers.
 * - This file includes createLoanFromPreset and the full API surface expected by the frontend.
 */

/* ----------------- CONFIG ----------------- */
const SS_ID = '1r0hpY799bB1rSL9fh-Z3r4pCe3L_I2zVXDU58uLL92k'; // <-- replace if needed
const PIN = "112233";

/* Sheet names */
const SHEETS = {
  SETTINGS: "Settings",
  CUSTOMERS: "Customers",
  LOANS: "Loans",
  PAYMENTS: "Payments",
  AUDIT: "Audit"
};

/* ---------- Helpers ---------- */
function getSS(){ return SpreadsheetApp.openById(SS_ID); }
function nowIso(){ return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function nowIsoTs(){ return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm-ss'); }
function uuid(){ return Utilities.getUuid(); }
function isValidDateString(d){ if(!d) return false; const t = new Date(d); return !isNaN(t.getTime()); }
function toNumber(v){ return (v === undefined || v === null || v === '') ? 0 : Number(v); }

/* ---------- One-time setup helper ---------- */
function setupDatabase(){
  const ss = getSS();
  const structures = {
    [SHEETS.SETTINGS]: ["Key","Value"],
    [SHEETS.CUSTOMERS]: ["customer_id","name","phone","city","created_at","notes","deleted"],
    [SHEETS.LOANS]: ["loan_id","customer_id","principal_amount","interest_rate","interest_type","start_date","term_months","status","last_interest_calc_date","outstanding_principal","accrued_interest","notes"],
    [SHEETS.PAYMENTS]: ["payment_id","loan_id","customer_id","payment_date","amount","payment_type","applied_to_interest","applied_to_principal","notes"],
    [SHEETS.AUDIT]: ["timestamp","action","details"]
  };

  for(const [name, headers] of Object.entries(structures)){
    let sheet = ss.getSheetByName(name);
    if(!sheet){
      sheet = ss.insertSheet(name);
      sheet.appendRow(headers);
    } else {
      const existing = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0] || [];
      let equal = true;
      if(existing.length !== headers.length) equal = false;
      else{
        for(let i=0;i<headers.length;i++){
          if(String((existing[i]||'')).trim() !== String(headers[i]).trim()){ equal = false; break; }
        }
      }
      if(!equal){
        sheet.getRange(1,1,1,headers.length).clearContent();
        sheet.getRange(1,1,1,headers.length).setValues([headers]);
      }
    }
  }

  const s = ss.getSheetByName(SHEETS.SETTINGS);
  const vals = s.getDataRange().getValues();
  const keys = (vals || []).map(r => String(r[0]||''));
  if(!keys.includes('NextLoanID')) s.appendRow(["NextLoanID","1001"]);
  if(!keys.includes('NextCustomerID')) s.appendRow(["NextCustomerID","5001"]);

  try {
    const lSheet = ss.getSheetByName(SHEETS.LOANS);
    if(lSheet){
      lSheet.getRange(2,3,2000,1).setNumberFormat('0.00');
      lSheet.getRange(2,4,2000,1).setNumberFormat('0.00');
      lSheet.getRange(2,10,2000,1).setNumberFormat('0.00');
      lSheet.getRange(2,11,2000,1).setNumberFormat('0.00');
    }
  } catch(e){}

  try {
    const pSheet = ss.getSheetByName(SHEETS.PAYMENTS);
    if(pSheet){
      pSheet.getRange(2,5,2000,1).setNumberFormat('0.00');
    }
  } catch(e){}

  return { success:true, message:'Database setup ensured' };
}

/* ---------- Reset Database (destroys and recreates sheets) ---------- */
function resetDatabase(){
  const ss = getSS();
  const toClear = [SHEETS.CUSTOMERS, SHEETS.LOANS, SHEETS.PAYMENTS, SHEETS.AUDIT, SHEETS.SETTINGS];
  toClear.forEach(name=>{
    const sh = ss.getSheetByName(name);
    if(sh) {
      try{ ss.deleteSheet(sh); } catch(e){ }
    }
  });

  const structures = {
    [SHEETS.SETTINGS]: ["Key","Value"],
    [SHEETS.CUSTOMERS]: ["customer_id","name","phone","city","created_at","notes","deleted"],
    [SHEETS.LOANS]: ["loan_id","customer_id","principal_amount","interest_rate","interest_type","start_date","term_months","status","last_interest_calc_date","outstanding_principal","accrued_interest","notes"],
    [SHEETS.PAYMENTS]: ["payment_id","loan_id","customer_id","payment_date","amount","payment_type","applied_to_interest","applied_to_principal","notes"],
    [SHEETS.AUDIT]: ["timestamp","action","details"]
  };

  for(const [name, headers] of Object.entries(structures)){
    const sh = ss.insertSheet(name);
    sh.clear();
    sh.appendRow(headers);
  }

  const s = ss.getSheetByName(SHEETS.SETTINGS);
  s.appendRow(["NextLoanID","1001"]);
  s.appendRow(["NextCustomerID","5001"]);

  const lSheet = ss.getSheetByName(SHEETS.LOANS);
  lSheet.getRange(2,3,2000,1).setNumberFormat('0.00');
  lSheet.getRange(2,4,2000,1).setNumberFormat('0.00');
  lSheet.getRange(2,10,2000,1).setNumberFormat('0.00');
  lSheet.getRange(2,11,2000,1).setNumberFormat('0.00');

  const pSheet = ss.getSheetByName(SHEETS.PAYMENTS);
  pSheet.getRange(2,5,2000,1).setNumberFormat('0.00');

  const a = ss.getSheetByName(SHEETS.AUDIT);
  a.getRange(1,1,1,3).setValues([["timestamp","action","details"]]);

  return { success:true, message:'Database reset complete. Sheets recreated with correct headers and formats.' };
}

/* ---------- Robust settings helper ---------- */
function getAndIncrementSetting(key, defaultVal, inc){
  const ss = getSS();
  let sSheet = ss.getSheetByName(SHEETS.SETTINGS);
  if(!sSheet){
    sSheet = ss.insertSheet(SHEETS.SETTINGS);
    sSheet.appendRow(["Key","Value"]);
  }
  const data = sSheet.getDataRange().getValues();
  let rowIndex = -1;
  if(data && data.length){
    for(let i=0;i<data.length;i++){
      if(String(data[i][0]) === String(key)){
        rowIndex = i+1;
        break;
      }
    }
  }
  if(rowIndex === -1){
    sSheet.appendRow([key, defaultVal]);
    rowIndex = sSheet.getLastRow();
  }
  const current = sSheet.getRange(rowIndex, 2).getValue();
  const num = Number(current) || Number(defaultVal);
  if(inc){
    sSheet.getRange(rowIndex, 2).setValue(num + 1);
  }
  return num;
}

/* ---------- Utilities for sheet data ---------- */
function getSheetRows(sheetName){
  const ss = getSS();
  const sh = ss.getSheetByName(sheetName);
  if(!sh) return [];
  const dataRange = sh.getDataRange();
  if(!dataRange) return [];
  const data = dataRange.getValues();
  if(!data || data.length < 2) return [];
  const headers = data[0];
  const rows = [];
  for(let i=1;i<data.length;i++){
    const row = {};
    for(let j=0;j<headers.length;j++){
      row[headers[j]] = data[i][j];
    }
    rows.push(row);
  }
  return rows;
}

function findRowIndexByCol(sheetName, colName, value){
  const ss = getSS();
  const sh = ss.getSheetByName(sheetName);
  if(!sh) return -1;
  const data = sh.getDataRange().getValues();
  if(!data || data.length <= 1) return -1;
  const headers = data[0];
  const idx = headers.indexOf(colName);
  if(idx === -1) return -1;
  for(let i=1;i<data.length;i++){
    if(String(data[i][idx]) === String(value)) return i+1; // sheet row
  }
  return -1;
}

/* ---------- JSON / JSONP helper ---------- */
/**
 * If `callback` parameter is provided in request query, returns JSONP (Javascript).
 * Otherwise returns JSON.
 */
function _output(obj, callback){
  const payload = JSON.stringify(obj);
  if(callback){
    return ContentService.createTextOutput(callback + '(' + payload + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  } else {
    return ContentService.createTextOutput(payload).setMimeType(ContentService.MimeType.JSON);
  }
}

/* ---------- API Entrypoints (doGet supports JSONP quick tests) ---------- */
function doGet(e){
  // simple GET-helper: health check or JSONP actions for quick testing
  try{
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
    const callback = e && e.parameter && e.parameter.callback ? e.parameter.callback : null;

    switch(action){
      case 'getCities':
        return _output(getCities(), callback);
      case 'getAnalyticsData':
        // Accept filters via query params (city, amountMin, amountMax, dateFrom, dateTo, limit)
        const payload = {
          city: e.parameter.city || null,
          amountMin: e.parameter.amountMin || null,
          amountMax: e.parameter.amountMax || null,
          dateFrom: e.parameter.dateFrom || null,
          dateTo: e.parameter.dateTo || null,
          limit: e.parameter.limit ? Number(e.parameter.limit) : null
        };
        return _output(getAnalyticsData(payload), callback);
      default:
        return _output({ status: "ok", message: "Loan Tracker API running. Use frontend to interact." }, callback);
    }
  }catch(err){
    return _output({ success:false, message: String(err) }, null);
  }
}

function doPost(e){
  try{
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const pin = body.pin || (body.payload && body.payload.pin) || '';
    if(String(pin) !== String(PIN)){
      return json({ success:false, message:'Unauthorized - invalid PIN' });
    }
    const action = body.action || '';
    const payload = body.payload || body || {};
    let res = { success:false, message:'Unknown action' };

    switch(action){
      case 'createCustomer': res = createCustomer(payload); break;
      case 'searchCustomer': res = searchCustomer(payload); break;
      case 'getCustomers': res = getCustomers(); break;
      case 'deleteCustomer': res = deleteCustomer(payload); break; // soft-delete
      case 'undeleteCustomer': res = undeleteCustomer(payload); break; // restore
      case 'createLoan': res = createLoan(payload); break;
      case 'createLoanFromPreset': res = createLoanFromPreset(payload); break;
      case 'getCustomerLoans': res = getCustomerLoans(payload); break;
      case 'getLoanDetails': res = getLoanDetails(payload); break;
      case 'applyPayment': res = applyPayment(payload); break;
      case 'getDashboardStats': res = getDashboardStats(); break;
      case 'getAnalyticsData': res = getAnalyticsData(payload); break;
      case 'getCities': res = getCities(); break;
      case 'exportPaymentsCSV': return exportPaymentsCSV(); // returns CSV content directly
      case 'backupSheets': res = backupSheets(); break;
      default: res = { success:false, message:'Unknown action' }; break;
    }
    return json(res);
  }catch(err){
    return json({ success:false, message: String(err), stack: err.stack });
  }
}

function json(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Customers ---------- */
function createCustomer(p){
  if(!p || !p.name || !p.phone) return { success:false, message:'name and phone required' };
  const ss = getSS();
  let cSheet = ss.getSheetByName(SHEETS.CUSTOMERS);
  if(!cSheet){
    cSheet = ss.insertSheet(SHEETS.CUSTOMERS);
    cSheet.appendRow(["customer_id","name","phone","city","created_at","notes","deleted"]);
  }
  const nextId = getAndIncrementSetting('NextCustomerID', 5001, true);
  const row = [nextId, p.name, p.phone, p.city || '', p.created_at || nowIso(), p.notes || '', '']; // deleted blank
  cSheet.appendRow(row);
  logAudit('createCustomer', `id:${nextId}, name:${p.name}`);
  return { success:true, customer_id: nextId };
}

function searchCustomer(p){
  const q = (p && p.query) ? String(p.query).toLowerCase() : '';
  const data = getSheetRows(SHEETS.CUSTOMERS);
  const results = data.filter(r=>{
    // skip deleted
    const d = r.deleted;
    if(d !== undefined && d !== null && String(d).trim() && String(d).trim() !== '0') return false;
    return (String(r.name||'').toLowerCase().includes(q) || String(r.phone||'').toLowerCase().includes(q) || String(r.city||'').toLowerCase().includes(q));
  }).slice(0, 50);
  return { success:true, results };
}

function getCustomers(){
  const data = getSheetRows(SHEETS.CUSTOMERS);
  const active = data.filter(r => {
    const d = r.deleted;
    if(d === undefined || d === null || String(d).trim() === '') return true;
    return !(String(d).trim() && String(d).trim() !== '0');
  });
  return { success:true, customers: active };
}

/* ---------- Soft-delete (marks deleted timestamp; no physical delete) ---------- */
function deleteCustomer(p){
  if(!p || !p.customer_id) return { success:false, message:'customer_id required' };
  const ss = getSS();
  const sh = ss.getSheetByName(SHEETS.CUSTOMERS);
  if(!sh) return { success:false, message:'Customers sheet missing' };
  const rowIdx = findRowIndexByCol(SHEETS.CUSTOMERS, 'customer_id', p.customer_id);
  if(rowIdx === -1) return { success:false, message:'Customer not found' };
  try{
    const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
    let delIdx = headers.indexOf('deleted') + 1;
    if(delIdx === 0){ // append header if missing
      delIdx = headers.length + 1;
      sh.getRange(1,delIdx).setValue('deleted');
    }
    const ts = nowIsoTs();
    sh.getRange(rowIdx, delIdx).setValue(ts); // mark deletion with timestamp
    logAudit('deleteCustomer', `id:${p.customer_id}, ts:${ts}`);
    return { success:true, customer_id: p.customer_id, deleted_at: ts };
  }catch(e){
    return { success:false, message: String(e) };
  }
}

/* ---------- Undelete (restore) ---------- */
function undeleteCustomer(p){
  if(!p || !p.customer_id) return { success:false, message:'customer_id required' };
  const ss = getSS();
  const sh = ss.getSheetByName(SHEETS.CUSTOMERS);
  if(!sh) return { success:false, message:'Customers sheet missing' };
  const rowIdx = findRowIndexByCol(SHEETS.CUSTOMERS, 'customer_id', p.customer_id);
  if(rowIdx === -1) return { success:false, message:'Customer not found' };
  try{
    const headers = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
    let delIdx = headers.indexOf('deleted') + 1;
    if(delIdx === 0) return { success:false, message:'deleted column not found' };
    sh.getRange(rowIdx, delIdx).clearContent();
    logAudit('undeleteCustomer', `id:${p.customer_id}`);
    return { success:true, customer_id: p.customer_id };
  }catch(e){
    return { success:false, message: String(e) };
  }
}

/* ---------- Loans & Interest ---------- */
function createLoan(p){
  if(!p || !p.customer_id || !p.principal_amount) return { success:false, message:'customer_id and principal_amount required' };
  const ss = getSS();
  let lSheet = ss.getSheetByName(SHEETS.LOANS);
  if(!lSheet){
    lSheet = ss.insertSheet(SHEETS.LOANS);
    lSheet.appendRow(["loan_id","customer_id","principal_amount","interest_rate","interest_type","start_date","term_months","status","last_interest_calc_date","outstanding_principal","accrued_interest","notes"]);
  }
  const nextId = getAndIncrementSetting('NextLoanID', 1001, true);

  const startDate = isValidDateString(p.start_date) ? p.start_date : nowIso();
  const principal = toNumber(p.principal_amount);
  const rate = toNumber(p.interest_rate || 0);
  const row = [
    nextId,
    p.customer_id,
    principal,
    rate,
    p.interest_type || 'Simple Interest',
    startDate,
    p.term_months || '',
    'Active',
    startDate,
    principal,
    0,
    p.notes || ''
  ];
  lSheet.appendRow(row);
  logAudit('createLoan', `loan:${nextId}, cust:${p.customer_id}, amt:${principal}, rate:${rate}`);
  return { success:true, loan_id: nextId };
}

/**
 * Create loan from frontend preset (simple fixed interest)
 * Payload expected:
 *  {
 *    customer_id: '1234',
 *    principal_amount: 5000,
 *    interest_rate_percent: 2,   // 2 means 2% (per month here as per preset usage)
 *    term_months: 12,
 *    interest_type: 'Simple Interest'  // optional
 *    start_date: 'YYYY-MM-DD'  // optional, defaults to today
 *    meta: { ... }             // optional extra info to store in notes
 *  }
 */
function createLoanFromPreset(p){
  try{
    if(!p || !p.customer_id || !p.principal_amount || !p.term_months || (p.interest_rate_percent === undefined || p.interest_rate_percent === null)){
      return { success:false, message:'customer_id, principal_amount, term_months and interest_rate_percent are required' };
    }

    const ss = getSS();
    let lSheet = ss.getSheetByName(SHEETS.LOANS);
    if(!lSheet){
      lSheet = ss.insertSheet(SHEETS.LOANS);
      lSheet.appendRow(["loan_id","customer_id","principal_amount","interest_rate","interest_type","start_date","term_months","status","last_interest_calc_date","outstanding_principal","accrued_interest","notes"]);
    }

    const principal = toNumber(p.principal_amount);
    const term = Number(p.term_months) || 0;
    const ratePercent = Number(p.interest_rate_percent) || 0;

    // Simple interest total = principal * (rate/100) * months
    const interestTotal = Number((principal * (ratePercent / 100) * term).toFixed(2));
    const totalPayable = Number((principal + interestTotal).toFixed(2));
    const monthlyInstallment = term > 0 ? Number((totalPayable / term).toFixed(2)) : totalPayable;

    const startDate = isValidDateString(p.start_date) ? p.start_date : nowIso();
    const nextId = getAndIncrementSetting('NextLoanID', 1001, true);

    // Store loan so that automatic accrual (calculateInterest) does NOT add more on top:
    // - set interest_rate = 0 (so the daily accrual uses 0%)
    // - set interest_type to indicate this is a flat/simple preset interest
    // - set outstanding_principal to principal + interestTotal (total owed)
    // - accrued_interest kept at 0 (interest baked into outstanding)
    const interestType = p.interest_type || 'Simple Fixed (preset)';
    const row = [
      nextId,
      p.customer_id,
      principal,
      0,                     // interest_rate set to 0 to prevent further automatic accrual
      interestType,
      startDate,
      term,
      'Active',
      startDate,
      totalPayable,          // outstanding_principal = principal + interestTotal
      0,                     // accrued_interest
      (function(){
        const meta = p.meta ? JSON.stringify(p.meta) : '';
        return `preset_rate:${ratePercent}%, preset_interest:${interestTotal}, total_payable:${totalPayable}, monthly:${monthlyInstallment}` + (meta ? `, meta:${meta}` : '');
      })()
    ];

    lSheet.appendRow(row);
    logAudit('createLoanFromPreset', `loan:${nextId}, cust:${p.customer_id}, principal:${principal}, ratePercent:${ratePercent}, term:${term}, interest:${interestTotal}`);

    return { success:true, loan_id: nextId, interest_total: interestTotal, total_payable: totalPayable, monthly_installment: monthlyInstallment };
  }catch(err){
    return { success:false, message: String(err), stack: err.stack || '' };
  }
}

/* Calculates interest for a loan and updates sheet's accrued_interest and last_interest_calc_date */
function calculateInterest(loanId){
  const ss = getSS();
  const lSheet = ss.getSheetByName(SHEETS.LOANS);
  if(!lSheet) return;
  const data = lSheet.getDataRange().getValues();
  if(!data || data.length < 2) return;
  const headers = data[0];
  let rowIndex = -1;
  for(let i=1;i<data.length;i++){
    if(String(data[i][0]) === String(loanId)){ rowIndex = i+1; break; }
  }
  if(rowIndex === -1) return;

  const row = lSheet.getRange(rowIndex,1,1,headers.length).getValues()[0];
  let loan = {};
  headers.forEach((h,idx)=> loan[h]=row[idx]);

  if(String(loan.status) !== 'Active') return;
  let outstanding = toNumber(loan.outstanding_principal);
  let accrued = toNumber(loan.accrued_interest);
  let lastCalc = loan.last_interest_calc_date ? new Date(loan.last_interest_calc_date) : new Date(loan.start_date || nowIso());
  lastCalc.setHours(0,0,0,0);
  const today = new Date(); today.setHours(0,0,0,0);
  let diffDays = Math.floor((today - lastCalc) / (1000*60*60*24));
  if(diffDays <= 0) return;

  const rateAnnual = toNumber(loan.interest_rate)/100;
  const type = String(loan.interest_type || 'Simple Interest');

  let added = 0;
  // Basic daily accrual using simple interest approximation
  added = outstanding * rateAnnual * (diffDays / 365.0);
  added = Number(added.toFixed(2));
  accrued = Number((accrued + added).toFixed(2));

  const lastIdx = headers.indexOf('last_interest_calc_date') + 1;
  const accruedIdx = headers.indexOf('accrued_interest') + 1;
  lSheet.getRange(rowIndex, lastIdx).setValue(nowIso());
  lSheet.getRange(rowIndex, accruedIdx).setValue(accrued);
}

/* Return loans for a customer after recalculating interest for each */
function getCustomerLoans(p){
  if(!p || !p.customer_id) return { success:false, message:'customer_id required' };
  const allLoans = getSheetRows(SHEETS.LOANS);
  const custLoans = allLoans.filter(l => String(l.customer_id) === String(p.customer_id));
  custLoans.forEach(l => calculateInterest(l.loan_id));
  const updated = getSheetRows(SHEETS.LOANS).filter(l => String(l.customer_id) === String(p.customer_id));
  return { success:true, loans: updated };
}

function getLoanDetails(p){
  if(!p || !p.loan_id) return { success:false, message:'loan_id required' };
  calculateInterest(p.loan_id);
  const loans = getSheetRows(SHEETS.LOANS);
  const loan = loans.find(l => String(l.loan_id) === String(p.loan_id));
  const payments = getSheetRows(SHEETS.PAYMENTS).filter(x => String(x.loan_id) === String(p.loan_id));
  return { success:true, loan: loan, payments: payments };
}

/* ---------- Payments ---------- */
function applyPayment(p){
  if(!p || !p.loan_id || !p.amount) return { success:false, message:'loan_id and amount required' };
  calculateInterest(p.loan_id);

  const ss = getSS();
  const lSheet = ss.getSheetByName(SHEETS.LOANS);
  const pSheet = ss.getSheetByName(SHEETS.PAYMENTS);
  if(!lSheet) return { success:false, message:'Loans sheet missing' };
  if(!pSheet) {
    const sh = ss.insertSheet(SHEETS.PAYMENTS);
    sh.appendRow(["payment_id","loan_id","customer_id","payment_date","amount","payment_type","applied_to_interest","applied_to_principal","notes"]);
  }

  const data = lSheet.getDataRange().getValues();
  const headers = data[0];
  let rowIndex = -1;
  for(let i=1;i<data.length;i++){
    if(String(data[i][0]) === String(p.loan_id)){ rowIndex = i+1; break; }
  }
  if(rowIndex === -1) return { success:false, message:'Loan not found' };

  const row = lSheet.getRange(rowIndex,1,1,headers.length).getValues()[0];
  let loan = {}; headers.forEach((h,idx)=> loan[h]=row[idx]);

  let outstanding = toNumber(loan.outstanding_principal);
  let accrued = toNumber(loan.accrued_interest);
  let paymentAmt = toNumber(p.amount);

  let applied_to_interest = 0;
  let applied_to_principal = 0;
  let remaining = paymentAmt;

  if(remaining >= accrued){
    applied_to_interest = accrued;
    remaining = Number((remaining - accrued).toFixed(2));
    accrued = 0;
  } else {
    applied_to_interest = remaining;
    accrued = Number((accrued - remaining).toFixed(2));
    remaining = 0;
  }

  if(remaining > 0){
    applied_to_principal = Math.min(remaining, outstanding);
    outstanding = Number((outstanding - applied_to_principal).toFixed(2));
    remaining = Number((remaining - applied_to_principal).toFixed(2));
  }

  let status = loan.status;
  if(outstanding <= 0.5 && accrued <= 0.5){
    outstanding = 0;
    accrued = 0;
    status = 'Closed';
  }

  const outIdx = headers.indexOf('outstanding_principal') + 1;
  const accIdx = headers.indexOf('accrued_interest') + 1;
  const statusIdx = headers.indexOf('status') + 1;
  lSheet.getRange(rowIndex, outIdx).setValue(outstanding);
  lSheet.getRange(rowIndex, accIdx).setValue(accrued);
  lSheet.getRange(rowIndex, statusIdx).setValue(status);
  const lastIdx = headers.indexOf('last_interest_calc_date') + 1;
  lSheet.getRange(rowIndex, lastIdx).setValue(nowIso());

  const payId = 'PAY-' + new Date().getTime();
  const pSheet2 = ss.getSheetByName(SHEETS.PAYMENTS);
  pSheet2.appendRow([ payId, p.loan_id, loan.customer_id, p.payment_date || nowIso(), paymentAmt, p.payment_type || 'Cash', applied_to_interest, applied_to_principal, p.notes || '' ]);

  logAudit('applyPayment', `loan:${p.loan_id}, amt:${paymentAmt}, int:${applied_to_interest}, prin:${applied_to_principal}`);
  return { success:true, applied_to_interest, applied_to_principal, new_outstanding: outstanding, new_accrued: accrued, status };
}

/* ---------- Reports & Helpers ---------- */
function getDashboardStats(){
  const loans = getSheetRows(SHEETS.LOANS);
  const payments = getSheetRows(SHEETS.PAYMENTS);
  let totalOutstanding = 0, totalInterestCollected = 0, activeLoans = 0, closedLoans = 0;
  loans.forEach(l=>{
    if(String(l.status) === 'Active'){
      totalOutstanding += toNumber(l.outstanding_principal) + toNumber(l.accrued_interest);
      activeLoans++;
    } else {
      closedLoans++;
    }
  });
  payments.forEach(p=>{
    totalInterestCollected += toNumber(p.applied_to_interest);
  });
  return { success:true, stats:{ totalOutstanding: Number(totalOutstanding.toFixed(2)), totalInterestCollected: Number(totalInterestCollected.toFixed(2)), activeLoans, closedLoans } };
}

/* Export payments CSV (returns ContentService CSV directly) */
function exportPaymentsCSV(){
  const ss = getSS();
  const pSheet = ss.getSheetByName(SHEETS.PAYMENTS);
  if(!pSheet) return ContentService.createTextOutput('payment_id,loan_id,customer_id,payment_date,amount,payment_type,applied_to_interest,applied_to_principal,notes').setMimeType(ContentService.MimeType.CSV);
  const data = pSheet.getDataRange().getValues();
  const csv = data.map(row => row.map(c=> {
    if(c === null || c === undefined) return '';
    if(typeof c === 'string') return '"' + c.replace(/"/g,'""') + '"';
    return String(c);
  }).join(',')).join('\n');
  return ContentService.createTextOutput(csv).setMimeType(ContentService.MimeType.CSV);
}

/* Backup sheets into a new spreadsheet and return URL */
function backupSheets(){
  const ss = getSS();
  const newName = ss.getName() + '_backup_' + nowIsoTs();
  const newSs = SpreadsheetApp.create(newName);
  const toCopy = [SHEETS.CUSTOMERS, SHEETS.LOANS, SHEETS.PAYMENTS, SHEETS.AUDIT, SHEETS.SETTINGS];
  toCopy.forEach(name=>{
    const sh = ss.getSheetByName(name);
    if(!sh) return;
    const vals = sh.getDataRange().getValues();
    const ns = newSs.insertSheet(name);
    ns.getRange(1,1,vals.length,vals[0].length).setValues(vals);
  });
  const s1 = newSs.getSheetByName('Sheet1');
  if(s1) newSs.deleteSheet(s1);
  return { success:true, url: newSs.getUrl() };
}

/* ---------- Audit ---------- */
function logAudit(action, details){
  const ss = getSS();
  let sh = ss.getSheetByName(SHEETS.AUDIT);
  if(!sh){
    sh = ss.insertSheet(SHEETS.AUDIT);
    sh.appendRow(["timestamp","action","details"]);
  }
  sh.appendRow([ new Date(), action, details || '' ]);
}

/* ---------- NEW: Cities endpoint (deduped) ---------- */
function getCities(){
  const allCustomersRaw = getSheetRows(SHEETS.CUSTOMERS);
  // filter deleted customers
  const allCustomers = allCustomersRaw.filter(c => {
    const d = c.deleted;
    if(d === undefined || d === null || String(d).trim() === '') return true;
    return !(String(d).trim() && String(d).trim() !== '0');
  });
  const cities = Array.from(new Set(allCustomers.map(c => (c.city || '').toString().trim()).filter(Boolean)));
  cities.sort();
  return { success:true, cities: cities };
}

/* ---------- NEW: Analytics endpoint (server-side aggregation)
   payload supports:
     { city: string|null, amountMin: number|null, amountMax: number|null, dateFrom: 'YYYY-MM-DD' | null, dateTo: 'YYYY-MM-DD' | null, limit: number|null }
*/
function getAnalyticsData(payload) {
  payload = payload || {};
  const cityFilter = payload.city ? String(payload.city).trim().toLowerCase() : null;
  const minFilter = (payload.amountMin !== undefined && payload.amountMin !== null && payload.amountMin !== '') ? Number(payload.amountMin) : null;
  const maxFilter = (payload.amountMax !== undefined && payload.amountMax !== null && payload.amountMax !== '') ? Number(payload.amountMax) : null;
  const limit = payload.limit ? Number(payload.limit) : null;
  const dateFrom = payload.dateFrom && isValidDateString(payload.dateFrom) ? new Date(payload.dateFrom) : null;
  const dateTo = payload.dateTo && isValidDateString(payload.dateTo) ? new Date(payload.dateTo) : null;
  if(dateTo) { dateTo.setHours(23,59,59,999); } // include whole day

  // filter out deleted customers for analytics
  const allCustomersRaw = getSheetRows(SHEETS.CUSTOMERS);
  const allCustomers = allCustomersRaw.filter(c => {
    const d = c.deleted;
    if(d === undefined || d === null || String(d).trim() === '') return true;
    return !(String(d).trim() && String(d).trim() !== '0');
  });

  const allLoans = getSheetRows(SHEETS.LOANS);
  const allPayments = getSheetRows(SHEETS.PAYMENTS);

  // map loans by customer
  const loansByCustomer = {};
  allLoans.forEach(l => {
    const cid = String(l.customer_id || '');
    loansByCustomer[cid] = loansByCustomer[cid] || [];
    l.principal_amount = toNumber(l.principal_amount);
    l.outstanding_principal = toNumber(l.outstanding_principal);
    l.accrued_interest = toNumber(l.accrued_interest);
    loansByCustomer[cid].push(l);
  });

  // payments by loan
  const paymentsByLoan = {};
  allPayments.forEach(p => {
    const lid = String(p.loan_id || '');
    paymentsByLoan[lid] = paymentsByLoan[lid] || [];
    p.amount = toNumber(p.amount);
    p.applied_to_interest = toNumber(p.applied_to_interest);
    p.applied_to_principal = toNumber(p.applied_to_principal);
    // optionally filter payments by dateFrom/dateTo when summing recovered amounts
    paymentsByLoan[lid].push(p);
  });

  const perCustomer = [];
  const perCity = {};

  allCustomers.forEach(c => {
    const cid = String(c.customer_id || '');
    const city = (c.city || '').toString();
    const loans = loansByCustomer[cid] || [];
    let disbursed = 0;
    let outstanding = 0;
    let recoveredFromPayments = 0;

    loans.forEach(l => {
      disbursed += toNumber(l.principal_amount);
      outstanding += toNumber(l.outstanding_principal) + toNumber(l.accrued_interest);

      const payments = paymentsByLoan[String(l.loan_id)] || [];
      payments.forEach(p => {
        // if date filters are present, respect them using payment_date
        if((dateFrom || dateTo) && p.payment_date){
          const pd = new Date(p.payment_date);
          if(isNaN(pd.getTime())) {
            // try fallback parse
            try { pd = new Date(String(p.payment_date)); } catch(e){}
          }
          if(dateFrom && pd < dateFrom) return;
          if(dateTo && pd > dateTo) return;
        }
        recoveredFromPayments += toNumber(p.amount);
      });
    });

    const principalRecoveredEstimate = Math.max(0, (disbursed - loans.reduce((s,x)=>s + toNumber(x.outstanding_principal), 0)));

    const customerRow = {
      customer_id: cid,
      name: c.name || '',
      city: city,
      disbursed: Number(disbursed.toFixed(2)),
      outstanding: Number(outstanding.toFixed(2)),
      recovered_total: Number(recoveredFromPayments.toFixed(2)),
      recovered_principal_estimate: Number(principalRecoveredEstimate.toFixed(2))
    };

    if(cityFilter && city.toLowerCase() !== cityFilter) return;
    if(minFilter !== null && customerRow.disbursed < minFilter) return;
    if(maxFilter !== null && customerRow.disbursed > maxFilter) return;

    const cityKey = city || '—';
    perCity[cityKey] = perCity[cityKey] || { disbursed:0, recovered_total:0, outstanding:0, customers:0 };
    perCity[cityKey].disbursed += customerRow.disbursed;
    perCity[cityKey].recovered_total += customerRow.recovered_total;
    perCity[cityKey].outstanding += customerRow.outstanding;
    perCity[cityKey].customers += 1;

    perCustomer.push(customerRow);
  });

  perCustomer.sort((a,b) => b.disbursed - a.disbursed);
  const limited = (limit && limit > 0) ? perCustomer.slice(0, limit) : perCustomer;

  const totals = limited.reduce((t,r)=> {
    t.disbursed += r.disbursed;
    t.recovered += r.recovered_total;
    t.outstanding += r.outstanding;
    return t;
  }, { disbursed:0, recovered:0, outstanding:0 });

  const cityRows = Object.keys(perCity).map(city => {
    return { city: city, disbursed: Number(perCity[city].disbursed.toFixed(2)), recovered: Number(perCity[city].recovered_total.toFixed(2)), outstanding: Number(perCity[city].outstanding.toFixed(2)), customers: perCity[city].customers };
  }).sort((a,b)=> b.disbursed - a.disbursed);

  return { success:true, rows: limited, totals: { disbursed: Number(totals.disbursed.toFixed(2)), recovered: Number(totals.recovered.toFixed(2)), outstanding: Number(totals.outstanding.toFixed(2)) }, perCity: cityRows };
}
