/**
 * Ai Pulse Marketing Murlidhar Maharaas Google Sheets backend.
 * Set CONFIG.SPREADSHEET_ID before deploying.
 */
const CONFIG = {
  SPREADSHEET_ID: '18_H4VAjuUa_tyCWScR-jCu9Tjc4k1Ab3akZzxUChQVM',
  LOCK_MS: 15000,
  HEADERS: {
    Products: ['ProductID','Name','Category','Emoji','Stock','LowStockLimit','CostPrice','Active','CreatedAt'],
    Sales: ['SaleID','DateTime','Subtotal','Discount','Total','PaymentMethod'],
    SaleItems: ['SaleItemID','SaleID','ProductID','ProductName','Quantity','UnitSellingPrice','LineTotal'],
    StockLog: ['LogID','DateTime','ProductID','ProductName','MovementType','QuantityChange','Reason','ReferenceID']
  }
};

function doGet() {
  setupDatabase();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Ai Pulse Marketing Murlidhar Maharaas')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function spreadsheet_() {
  const id = CONFIG.SPREADSHEET_ID;
  if (!id || id.startsWith('PASTE_')) throw new Error('Set CONFIG.SPREADSHEET_ID in Code.gs first.');
  return SpreadsheetApp.openById(id);
}
function setupDatabase() {
  const ss = spreadsheet_();
  Object.entries(CONFIG.HEADERS).forEach(([name, headers]) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1,1,1,headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1,1,1,headers.length).setFontWeight('bold');
      return;
    }
    const actual = sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if (headers.some((h,i) => actual[i] !== h)) {
      throw new Error('Header mismatch in "'+name+'". Existing data was not changed. If this tab contains only test data, rename it as a backup and rerun setupDatabase to create a clean tab.');
    }
  });
}
function objects_(sh) {
  const v=sh.getDataRange().getValues();
  if(v.length<2)return [];
  const h=v[0].map(String);
  return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])));
}
function getData() {
  setupDatabase();
  const ss=spreadsheet_();
  const products=objects_(ss.getSheetByName('Products')).map(p=>({
    id:String(p.ProductID),name:String(p.Name),category:String(p.Category),emoji:String(p.Emoji||'🍽️'),
    stock:Number(p.Stock)||0,low:Number(p.LowStockLimit)||0,cost:Number(p.CostPrice)||0,
    active:String(p.Active).toLowerCase()!=='false'
  }));
  const sales=objects_(ss.getSheetByName('Sales')).map(s=>{
    const dt=s.DateTime instanceof Date?s.DateTime:new Date(s.DateTime);
    return {id:String(s.SaleID),dateTime:dt.toISOString(),
      dateKey:Utilities.formatDate(dt,Session.getScriptTimeZone(),'yyyy-MM-dd'),
      date:Utilities.formatDate(dt,Session.getScriptTimeZone(),'dd/MM/yyyy'),
      timeLabel:Utilities.formatDate(dt,Session.getScriptTimeZone(),'hh:mm a'),
      subtotal:+s.Subtotal||0,discount:+s.Discount||0,total:+s.Total||0,payment:String(s.PaymentMethod),items:[]};
  });
  const byId=Object.fromEntries(sales.map(s=>[s.id,s]));
  objects_(ss.getSheetByName('SaleItems')).forEach(i=>{
    const s=byId[String(i.SaleID)]; if(s)s.items.push({productId:String(i.ProductID),name:String(i.ProductName),qty:+i.Quantity||0,price:+i.UnitSellingPrice||0,lineTotal:+i.LineTotal||0});
  });
  return {products,sales};
}
function whole_(v,label,min){const n=Number(v);if(!Number.isInteger(n)||n<min)throw new Error(label+' must be a whole number >= '+min+'.');return n;}
function amount_(v,label){const n=Number(v);if(!Number.isFinite(n)||n<0)throw new Error(label+' must be zero or greater.');return n;}
function id_(p){return p+'-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();}
function stockLogs_(rows){if(rows.length){const sh=spreadsheet_().getSheetByName('StockLog');sh.getRange(sh.getLastRow()+1,1,rows.length,rows[0].length).setValues(rows);}}
function addProduct(d) {
  setupDatabase();
  const name=String(d.name||'').trim(),category=String(d.category||'').trim();
  const stock=whole_(d.stock,'Opening stock',0),low=whole_(d.low,'Low-stock limit',0),cost=amount_(d.cost||0,'Cost price');
  if(!name||!category)throw new Error('Product name and category are required.');
  const lock=LockService.getScriptLock();lock.waitLock(CONFIG.LOCK_MS);
  try {
    const ss=spreadsheet_(),sh=ss.getSheetByName('Products');
    if(objects_(sh).some(p=>String(p.Name).trim().toLowerCase()===name.toLowerCase()&&String(p.Active).toLowerCase()!=='false'))throw new Error('An active product with this name already exists.');
    const id=id_('P'),now=new Date();
    sh.appendRow([id,name,category,d.emoji||'🍽️',stock,low,cost,true,now]);
    if(stock)stockLogs_([[id_('L'),now,id,name,'OPENING',stock,'Opening stock',id]]);
    return {productId:id,data:getData()};
  } finally {lock.releaseLock();}
}
function deleteProduct(productId) {
  setupDatabase();const lock=LockService.getScriptLock();lock.waitLock(CONFIG.LOCK_MS);
  try {
    const sh=spreadsheet_().getSheetByName('Products'),v=sh.getDataRange().getValues();
    const i=v.findIndex((r,n)=>n>0&&String(r[0])===String(productId));
    if(i<0)throw new Error('Product not found.');
    if(String(v[i][7]).toLowerCase()==='false')throw new Error('Product is already inactive.');
    sh.getRange(i+1,8).setValue(false);
    stockLogs_([[id_('L'),new Date(),String(v[i][0]),String(v[i][1]),'REMOVED',0,'Removed from active inventory',String(productId)]]);
    return {data:getData()};
  } finally {lock.releaseLock();}
}
function restockProduct(d) {
  setupDatabase();const qty=whole_(d.qty,'Restock quantity',1),lock=LockService.getScriptLock();lock.waitLock(CONFIG.LOCK_MS);
  try {
    const sh=spreadsheet_().getSheetByName('Products'),v=sh.getDataRange().getValues();
    const i=v.findIndex((r,n)=>n>0&&String(r[0])===String(d.productId)&&String(r[7]).toLowerCase()!=='false');
    if(i<0)throw new Error('Active product not found.');
    sh.getRange(i+1,5).setValue((+v[i][4]||0)+qty);
    stockLogs_([[id_('L'),new Date(),String(v[i][0]),String(v[i][1]),'RESTOCK',qty,String(d.reason||'Restock'),String(d.productId)]]);
    return {data:getData()};
  } finally {lock.releaseLock();}
}
function recordSale(d) {
  setupDatabase();
  if(!d||!Array.isArray(d.items)||!d.items.length)throw new Error('Add at least one item.');
  if(!['Cash','UPI'].includes(String(d.payment)))throw new Error('Payment must be Cash or UPI.');
  const discount=amount_(d.discount||0,'Discount'),lock=LockService.getScriptLock();lock.waitLock(CONFIG.LOCK_MS);
  try {
    const ss=spreadsheet_(),sh=ss.getSheetByName('Products'),v=sh.getDataRange().getValues(),map=new Map();
    v.slice(1).forEach((r,i)=>map.set(String(r[0]),{row:i+2,r}));
    const items=[];let subtotal=0;
    d.items.forEach(x=>{
      const p=map.get(String(x.productId)),qty=whole_(x.qty,'Quantity',1),price=amount_(x.price,'Selling price');
      if(price<=0)throw new Error('Every selling price must be greater than ₹0.');
      if(!p||String(p.r[7]).toLowerCase()==='false')throw new Error('A selected product is no longer active.');
      const stock=+p.r[4]||0;if(stock<qty)throw new Error('Insufficient stock for '+p.r[1]+'. Available: '+stock);
      items.push({row:p.row,id:String(p.r[0]),name:String(p.r[1]),qty,price,line:qty*price,stock});subtotal+=qty*price;
    });
    if(discount>subtotal)throw new Error('Discount cannot exceed subtotal.');
    const now=new Date(),saleId=id_('S');
    ss.getSheetByName('Sales').appendRow([saleId,now,subtotal,discount,subtotal-discount,String(d.payment)]);
    const itemRows=[],logs=[];
    items.forEach(x=>{
      itemRows.push([id_('I'),saleId,x.id,x.name,x.qty,x.price,x.line]);
      logs.push([id_('L'),now,x.id,x.name,'SALE',-x.qty,'Sale',saleId]);
      sh.getRange(x.row,5).setValue(x.stock-x.qty);
    });
    const si=ss.getSheetByName('SaleItems');si.getRange(si.getLastRow()+1,1,itemRows.length,itemRows[0].length).setValues(itemRows);
    stockLogs_(logs);
    return {id:saleId,data:getData()};
  } finally {lock.releaseLock();}
}

/**
 * Add these functions to your existing Code.gs.
 * Prize-wheel settings are stored in Script Properties, shared by deployments
 * of this Apps Script project, rather than only in one browser's localStorage.
 */
const WHEEL_CONFIG_PROPERTY_KEY = 'AIPULSE_PRIZE_WHEEL_CONFIG_V1';

function getWheelConfig() {
  const raw = PropertiesService.getScriptProperties().getProperty(WHEEL_CONFIG_PROPERTY_KEY);
  if (!raw) return null; // Frontend will use its built-in defaults.
  try {
    const prizes = JSON.parse(raw);
    return validateWheelConfig_(prizes);
  } catch (err) {
    throw new Error('Saved wheel settings are invalid. Reset the wheel settings and save again.');
  }
}

function saveWheelConfig(prizes) {
  const valid = validateWheelConfig_(prizes);
  PropertiesService.getScriptProperties().setProperty(WHEEL_CONFIG_PROPERTY_KEY, JSON.stringify(valid));
  return { success: true, count: valid.length };
}

function resetWheelConfig() {
  PropertiesService.getScriptProperties().deleteProperty(WHEEL_CONFIG_PROPERTY_KEY);
  return { success: true };
}

function validateWheelConfig_(prizes) {
  if (!Array.isArray(prizes) || prizes.length < 2 || prizes.length > 24) {
    throw new Error('Wheel must contain between 2 and 24 prize segments.');
  }
  let total = 0;
  const valid = prizes.map((p, i) => {
    const label = String(p && p.label || '').trim();
    const percent = Number(p && p.percent);
    if (!label || label.length > 60) throw new Error('Prize ' + (i + 1) + ' needs a name of 1–60 characters.');
    if (!Number.isFinite(percent) || percent <= 0 || percent > 100) throw new Error('Prize ' + (i + 1) + ' has an invalid percentage.');
    total += percent;
    const color = /^#[0-9a-fA-F]{6}$/.test(String(p.color || '')) ? String(p.color) : '#79c9f5';
    const text = /^#[0-9a-fA-F]{6}$/.test(String(p.text || '')) ? String(p.text) : '#171923';
    const kind = ['spin','free','none','next10','current10'].includes(p.kind) ? p.kind : 'free';
    return { label, percent, color, text, kind };
  });
  if (Math.abs(total - 100) >= 0.011) throw new Error('Prize percentages must total 100%. Current total: ' + total.toFixed(2) + '%.');
  return valid;
}