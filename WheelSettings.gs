/**
 * Ai Pulse prize-wheel settings, stored in the SAME spreadsheet as sales.
 * Add this as a NEW Apps Script file named WheelSettings.gs.
 * Requires your existing spreadsheet_() helper from Code.gs.
 *
 * Tab: WheelSettings
 * Columns: Position, Prize, Percentage, Color, TextColor, PrizeType
 * Do not modify headers or reorder columns.
 */
const WHEEL_SHEET_NAME = 'WheelSettings';
const WHEEL_SHEET_HEADERS = ['Position','Prize','Percentage','Color','TextColor','PrizeType'];

function wheelSheet_() {
  const ss = spreadsheet_(); // Existing backend's Google Sheets connection.
  let sh = ss.getSheetByName(WHEEL_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(WHEEL_SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,WHEEL_SHEET_HEADERS.length).setValues([WHEEL_SHEET_HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,WHEEL_SHEET_HEADERS.length).setFontWeight('bold');
  } else {
    const current = sh.getRange(1,1,1,WHEEL_SHEET_HEADERS.length).getDisplayValues()[0];
    if (WHEEL_SHEET_HEADERS.some((h,i)=>current[i]!==h))
      throw new Error('WheelSettings tab headers do not match. Back up and correct the headers; existing data was not overwritten.');
  }
  return sh;
}
function validateWheelConfig_(prizes) {
  if (!Array.isArray(prizes) || prizes.length < 2 || prizes.length > 24)
    throw new Error('Wheel must contain between 2 and 24 segments.');
  let sum = 0;
  const valid = prizes.map((p,i)=>{
    const label=String(p && p.label || '').trim();
    const percent=Number(p && p.percent);
    if(!label || label.length>60)throw new Error('Prize '+(i+1)+' must have a name of 1–60 characters.');
    if(!Number.isFinite(percent)||percent<=0||percent>100)throw new Error('Invalid percentage for prize '+(i+1)+'.');
    const color=/^#[0-9a-f]{6}$/i.test(String(p.color||''))?String(p.color):'#79c9f5';
    const text=/^#[0-9a-f]{6}$/i.test(String(p.text||''))?String(p.text):'#171923';
    const kind=['spin','free','none','next10','current10'].includes(p.kind)?p.kind:'free';
    sum+=percent;
    return {label,percent,color,text,kind};
  });
  if(Math.abs(sum-100)>=0.011)throw new Error('Wheel percentages must total 100%. Current total: '+sum.toFixed(2)+'%.');
  return valid;
}
function getWheelConfig() {
  const sh=wheelSheet_(),last=sh.getLastRow();
  if(last<2)return null; // Use built-in wheel defaults.
  const rows=sh.getRange(2,1,last-1,6).getValues()
    .filter(r=>r[0]!==''&&r[1]!=='')
    .sort((a,b)=>Number(a[0])-Number(b[0]));
  if(!rows.length)return null;
  return validateWheelConfig_(rows.map(r=>({
    label:String(r[1]),percent:Number(r[2]),color:String(r[3]),text:String(r[4]),kind:String(r[5])
  })));
}
function saveWheelConfig(prizes) {
  const valid=validateWheelConfig_(prizes);
  const lock=LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh=wheelSheet_();
    // Write a complete configuration; old extra rows are cleared.
    const old=sh.getLastRow();
    if(old>1)sh.getRange(2,1,old-1,6).clearContent();
    const values=valid.map((p,i)=>[i+1,p.label,p.percent,p.color,p.text,p.kind]);
    sh.getRange(2,1,values.length,6).setValues(values);
    SpreadsheetApp.flush();
    return {success:true,count:valid.length,storage:'Google Sheets'};
  } finally {lock.releaseLock();}
}
function resetWheelConfig() {
  const lock=LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh=wheelSheet_(),last=sh.getLastRow();
    if(last>1)sh.getRange(2,1,last-1,6).clearContent();
    SpreadsheetApp.flush();
    return {success:true};
  } finally {lock.releaseLock();}
}