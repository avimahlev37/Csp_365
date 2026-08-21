'use strict';
let priceList=[];let selectedRow=null;let activeQuoteBlock=null;
const PRICE_DB_NAME='QuoteCheckerDB',PRICE_DB_VERSION=1,PRICE_STORE='priceListStore',PRICE_DATA_KEY='priceList',PRICE_META_KEY='priceListMeta';
const TAB=String.fromCharCode(9),NL=String.fromCharCode(10);
document.addEventListener('DOMContentLoaded',initApp);
async function initApp(){document.getElementById('quoteDate').valueAsDate=new Date();await loadStoredPriceList();addQuoteBlock('אופציה א׳ - התחייבות שנתית');document.getElementById('priceFile').addEventListener('change',handlePriceFile);document.getElementById('segmentFilter').addEventListener('change',()=>{updateProductOptions();document.querySelectorAll('.sheetBody tr').forEach(r=>{const p=r.querySelector('.product');if(p&&p.value.trim())handleRowChange(r,p);});});document.getElementById('quoteDataFile').addEventListener('change',handleQuoteDataFile);document.addEventListener('paste',handleSheetPaste,true);runTests();}
function openPriceDb(){return new Promise((resolve,reject)=>{if(!window.indexedDB){reject(new Error('IndexedDB is not supported'));return;}const request=indexedDB.open(PRICE_DB_NAME,PRICE_DB_VERSION);request.onupgradeneeded=e=>{const db=e.target.result;if(!db.objectStoreNames.contains(PRICE_STORE))db.createObjectStore(PRICE_STORE);};request.onsuccess=()=>resolve(request.result);request.onerror=()=>reject(request.error);});}
async function idbSet(key,value){const db=await openPriceDb();return new Promise((resolve,reject)=>{const tx=db.transaction(PRICE_STORE,'readwrite');tx.objectStore(PRICE_STORE).put(value,key);tx.oncomplete=()=>{db.close();resolve();};tx.onerror=()=>{db.close();reject(tx.error);};});}
async function idbGet(key){const db=await openPriceDb();return new Promise((resolve,reject)=>{const tx=db.transaction(PRICE_STORE,'readonly');const request=tx.objectStore(PRICE_STORE).get(key);request.onsuccess=()=>resolve(request.result);request.onerror=()=>reject(request.error);tx.oncomplete=()=>db.close();});}
async function loadStoredPriceList(){try{localStorage.removeItem('quoteCheckerPriceList');localStorage.removeItem('quoteCheckerPriceListMeta');}catch(e){}try{const stored=await idbGet(PRICE_DATA_KEY);const meta=await idbGet(PRICE_META_KEY);if(Array.isArray(stored)&&stored.length){priceList=stored;updateSegmentOptions();updateProductOptions();showPriceListLoadedStatus(meta?.fileName||'מחירון שמור',meta?.loadedAt||'');return;}}catch(err){console.warn(err);}priceList=[];updateSegmentOptions();updateProductOptions();setStatus('לא נטען מחירון',false);}
async function saveStoredPriceList(fileName){const meta={fileName:fileName||'מחירון',loadedAt:new Date().toISOString()};try{await idbSet(PRICE_DATA_KEY,priceList);await idbSet(PRICE_META_KEY,meta);}catch(err){console.error(err);alert('המחירון נטען, אבל לא הצלחנו לשמור אותו אוטומטית בדפדפן.');}showPriceListLoadedStatus(meta.fileName,meta.loadedAt);}
function showPriceListLoadedStatus(fileName,loadedAt){const rows=priceList.filter(x=>getSkuTitle(x));const unique=[...new Set(rows.map(x=>getSkuTitle(x)))].length;setStatus(`קובץ מחירון נטען בהצלחה | ${priceList.length} שורות | ${unique} מוצרים ייחודיים | נטען בתאריך: ${formatDateTime(loadedAt)} | קובץ: ${fileName}`,true);}
function formatDateTime(v){const d=new Date(v);return Number.isNaN(d.getTime())?(v||'לא ידוע'):d.toLocaleString('he-IL',{dateStyle:'short',timeStyle:'short'});}
function runTests(){console.assert(typeof exportExcel==='function','exportExcel should be defined');console.assert(typeof addRow==='function','addRow should be defined');console.assert(typeof addQuoteBlock==='function','addQuoteBlock should be defined');console.assert(typeof toggleBulkBox==='function','toggleBulkBox should be defined');console.assert(typeof toggleManualRow==='function','toggleManualRow exists');console.assert(typeof toggleCustomerView==='function','toggleCustomerView exists');console.assert(typeof copyColumnValues==='function','copyColumnValues exists');console.assert(mapOldCommitment('Annual')==='annual','Annual maps');console.assert(mapOldPayment('P1Y')==='P1Y','P1Y maps');console.assert(mapOldCommitment('Triennial')==='3year','Triennial maps');console.assert(mapOldPayment('P3Y')==='P3Y','P3Y maps');console.assert(getSkuTitle({'"SkuTitle"':'Test Product'})==='Test Product','Quoted SkuTitle');console.assert(getNumericField({'"UnitPrice"':'"12.50"'},['UnitPrice'])===12.5,'Quoted UnitPrice');console.assert(buildCustomerCopyText([{product:'A',qty:'2',sell:'3.00',total:'6.00'}]).text.includes(['A','2','3.00','6.00'].join(TAB)),'Customer copy numeric');console.assert(parseMoneyInput('$1,234.50')===1234.5,'Money paste parser works');}
function setStatus(t,ok=false){document.getElementById('loadStatus').textContent=t;const i=document.getElementById('loadIndicator');if(i)i.style.background=ok?'#1a7f37':'#d1242f';}
function money(n){return '$'+(Number(n)||0).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});}
function normalizeText(v){return String(v||'').trim().toLowerCase();}
function cleanHeaderName(n){return String(n||'').replace(String.fromCharCode(65279),'').replaceAll('"','').replaceAll("'",'').replaceAll(' ','').trim();}
function cleanCellValue(v){if(v===null||v===undefined)return'';return String(v).replace(String.fromCharCode(65279),'').replace(/^"|"$/g,'').replace(/^'|'$/g,'').trim();}
function normalizePriceListRows(rows){return(rows||[]).map(row=>{const o={};Object.keys(row||{}).forEach(k=>{o[cleanHeaderName(k)]=cleanCellValue(row[k]);});return o;});}
function getField(rec,names){if(!rec)return'';const m=new Map(Object.keys(rec).map(k=>[cleanHeaderName(k).toLowerCase(),k]));for(const n of names){const k=m.get(cleanHeaderName(n).toLowerCase());if(k&&rec[k]!==undefined&&rec[k]!==null&&rec[k]!=='')return rec[k];}return'';}
function getSkuTitle(r){return cleanCellValue(getField(r,['SkuTitle']));}
function getNumericField(r,names){const raw=getField(r,names);if(raw===''||raw===null||raw===undefined)return 0;const v=Number(cleanCellValue(raw).replace(/,/g,'').replace('$','').replaceAll('"','').trim());return Number.isNaN(v)?0:v;}
function getSelectedSegment(){return document.getElementById('segmentFilter')?.value||'';}
function rowMatchesSegment(row){const s=getSelectedSegment();return !s||cleanCellValue(getField(row,['Segment']))===s;}
function getProductTitles(){return[...new Set(priceList.filter(rowMatchesSegment).map(getSkuTitle).filter(t=>typeof t==='string'&&t.trim()))].sort();}
function updateSegmentOptions(){const sel=document.getElementById('segmentFilter');if(!sel)return;const cur=sel.value;const segs=[...new Set(priceList.map(r=>cleanCellValue(getField(r,['Segment']))).filter(Boolean))].sort();sel.innerHTML='<option value="">הכל</option>';segs.forEach(s=>{const o=document.createElement('option');o.value=s;o.textContent=s;sel.appendChild(o);});sel.value=segs.includes(cur)?cur:'';}
function updateProductOptions(){const dl=document.getElementById('productOptions');if(!dl)return;dl.innerHTML='';getProductTitles().forEach(t=>{const o=document.createElement('option');o.value=t;dl.appendChild(o);});}
function mapOldCommitment(v){const t=normalizeText(v);if(t.includes('triennial')||t.includes('3 years')||t.includes('36 months')||t.includes('p3y'))return'3year';if(t.includes('annual')||t.includes('שנתי'))return'annual';if(t.includes('monthly')||t.includes('חודשי'))return'monthly';return'';}
function mapOldPayment(v){const t=normalizeText(v);if(t.includes('p1m')||t.includes('חודשי'))return'P1M';if(t.includes('p1y')||t.includes('שנתי'))return'P1Y';if(t.includes('p3y'))return'P3Y';return'';}
function setActiveBlock(block){activeQuoteBlock=block;document.querySelectorAll('.quote-block').forEach(b=>b.classList.remove('active'));if(block)block.classList.add('active');updateSummary();}
function addQuoteBlock(title='הצעת מחיר נוספת'){const c=document.getElementById('quotesContainer');const b=document.createElement('div');b.className='quote-block';b.innerHTML=`<div class="quote-block-header"><label style="display:flex;align-items:center;gap:6px;font-size:13px;white-space:nowrap"><input type="checkbox" class="quoteInclude" checked /> חשב</label><input class="quoteTitle" value="${escapeHtml(title)}" /><button type="button" class="copy-customer-btn primary">העתק ללקוח</button><button type="button" class="copy-internal-btn primary">העתק פנימי</button><button type="button" class="duplicate-block-btn">שכפל הצעה</button><button type="button" class="danger delete-block-btn">מחק בלוק</button><button type="button" class="add-row-btn">הוסף שורה</button></div><div class="sheet-wrap"><table class="sheet"><colgroup><col style="width:42px"><col style="width:420px"><col style="width:72px"><col style="width:130px"><col style="width:130px"><col style="width:120px"><col style="width:110px"><col style="width:120px"><col style="width:120px"><col style="width:160px"><col style="width:90px"></colgroup><thead><tr><th class="corner">#</th><th>שם מוצר <button type="button" class="copy-column-btn" data-copy-column="product" title="העתק את כל שמות המוצרים">⧉</button></th><th>כמות <button type="button" class="copy-column-btn" data-copy-column="qty" title="העתק את כל הכמויות">⧉</button></th><th>סוג התחייבות <button type="button" class="apply-column-btn" data-apply="commitment" title="החל את ערך השורה הראשונה על כל הטבלה">▼</button></th><th>תשלום <button type="button" class="apply-column-btn" data-apply="payment" title="החל את ערך השורה הראשונה על כל הטבלה">▼</button></th><th>עלות ליח' <button type="button" class="copy-column-btn" data-copy-column="cost" title="העתק את כל העלויות ליחידה">⧉</button></th><th>אחוז רווח <button type="button" class="apply-column-btn" data-apply="margin" title="החל את ערך השורה הראשונה על כל הטבלה">▼</button></th><th>מחיר מכירה ליח' <button type="button" class="copy-column-btn" data-copy-column="sell" title="העתק את כל מחירי המכירה ליחידה">⧉</button></th><th>סה״כ שורה</th><th>בדיקה</th><th>ידני</th></tr></thead><tbody class="sheetBody"></tbody></table></div>`;c.appendChild(b);b.addEventListener('click',e=>{e.stopPropagation();setActiveBlock(b);});b.querySelector('.copy-customer-btn').addEventListener('click',e=>{e.stopPropagation();copyCustomerTable(b);});b.querySelector('.copy-internal-btn').addEventListener('click',e=>{e.stopPropagation();copyInternalTable(b);});b.querySelector('.duplicate-block-btn').addEventListener('click',()=>duplicateQuoteBlock(b));b.querySelector('.add-row-btn').addEventListener('click',()=>addRow({},b));b.querySelector('.delete-block-btn').addEventListener('click',()=>deleteQuoteBlock(b));b.querySelector('.quoteInclude').addEventListener('change',updateSummary);b.querySelector('.quoteTitle').addEventListener('input',updateSummary);b.querySelectorAll('.apply-column-btn').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();applyFirstRowValueToBlock(b,btn.dataset.apply);}));b.querySelectorAll('.copy-column-btn').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();copyColumnValues(b,btn.dataset.copyColumn);}));setActiveBlock(b);for(let i=0;i<5;i++)addRow({},b);}

function getCopyColumnLabel(cls){return{product:'שמות המוצרים',qty:'כמויות',cost:'עלויות ליחידה',sell:'מחירי מכירה ליחידה'}[cls]||'עמודה';}
function copyColumnValues(block,cls){
const values=[...block.querySelectorAll('.sheetBody tr')]
.map(row=>row.querySelector('.'+cls)?.value||'')
.map(v=>String(v).trim())
.filter(Boolean);
if(!values.length){alert('אין ערכים להעתקה בעמודה זו');return;}
fallbackCopyText(values.join(NL));
}
function applyFirstRowValueToBlock(block,cls){const rows=[...block.querySelectorAll('.sheetBody tr')];if(rows.length<2)return;const firstInput=rows[0].querySelector('.'+cls);if(!firstInput)return;const valueToApply=firstInput.value;rows.slice(1).forEach(row=>{const input=row.querySelector('.'+cls);if(!input)return;input.value=valueToApply;if(cls==='commitment'){enforceBusinessRules(row);handleRowChange(row,row.querySelector('.commitment'));return;}if(cls==='payment'){enforceBusinessRules(row);row.querySelector('.payment').value=valueToApply;handleRowChange(row,row.querySelector('.payment'));return;}if(cls==='margin'){handleRowChange(row,row.querySelector('.margin'));return;}handleRowChange(row,input);});updateSummary();}
function addRow(data={},targetBlock=null){const block=targetBlock||activeQuoteBlock||document.querySelector('.quote-block');if(!block)return;const tb=block.querySelector('.sheetBody');const row=document.createElement('tr');row.innerHTML=`<th class="row-num"></th><td class="product-cell"><input class="product" placeholder="הקלד שם מוצר" value="${escapeHtml(data.product||'')}" /><div class="autocomplete-list"></div></td><td><input type="text" class="qty" min="0" value="${data.qty??1}" /></td><td><select class="commitment"><option value="annual">שנתי</option><option value="monthly">חודשי</option><option value="3year">3 שנים</option></select></td><td><select class="payment"><option value="P1Y">שנתי</option><option value="P1M">חודשי</option><option value="P3Y">תלת־שנתי</option></select></td><td><input type="text" class="cost" value="${data.cost||''}" /></td><td><input type="number" class="margin" value="${data.margin??15}" /></td><td><input type="text" class="sell" value="${data.sell||''}" /></td><td><input type="text" class="lineTotal" readonly /></td><td class="checkCell"></td><td><button type="button" class="manualBtn">ידני</button></td>`;tb.appendChild(row);row.querySelector('.commitment').value=data.commitment||'annual';enforceBusinessRules(row);row.querySelector('.payment').value=data.payment||row.querySelector('.payment').value||'P1Y';row.addEventListener('click',e=>{e.stopPropagation();selectedRow=row;setActiveBlock(block);document.querySelectorAll('.sheetBody tr').forEach(r=>r.style.outline='none');row.style.outline='2px solid #0969da';});row.addEventListener('input',e=>{if(e.target.classList.contains('product'))showProductAutocomplete(row,e.target.value);handleRowChange(row,e.target);});row.addEventListener('change',e=>handleRowChange(row,e.target));row.querySelector('.product').addEventListener('focus',e=>showProductAutocomplete(row,e.target.value));row.querySelector('.product').addEventListener('keydown',e=>{if(e.key==='Escape')hideAllAutocompleteLists();});row.querySelector('.manualBtn').addEventListener('click',()=>toggleManualRow(row));attachNumberFormatting(row);refreshRowNumbers(block);handleRowChange(row,row.querySelector('.product'));['qty','cost','sell','lineTotal'].forEach(cls=>{const input=row.querySelector('.'+cls);if(input&&input.value){const decimals=cls==='qty'?0:2;input.value=formatDisplayNumber(input.value,decimals);}});}
function showProductAutocomplete(row,txt){const list=row.querySelector('.autocomplete-list');if(!list)return;const s=normalizeText(txt);const m=getProductTitles().filter(t=>normalizeText(t).includes(s)).slice(0,50);list.innerHTML='';if(!m.length){list.style.display='none';return;}m.forEach(t=>{const item=document.createElement('div');item.className='autocomplete-item';item.textContent=t;item.title=t;item.addEventListener('mousedown',e=>{e.preventDefault();const input=row.querySelector('.product');input.value=t;list.style.display='none';handleRowChange(row,input);});list.appendChild(item);});list.style.display='block';}
function hideAllAutocompleteLists(){document.querySelectorAll('.autocomplete-list').forEach(l=>l.style.display='none');}
document.addEventListener('click',e=>{if(!e.target.closest||!e.target.closest('.product-cell'))hideAllAutocompleteLists();});
function findProductRecord(row){const prod=row.querySelector('.product').value.trim().toLowerCase();const type=row.querySelector('.commitment').value;const pay=row.querySelector('.payment').value;let rec=priceList.find(r=>rowMatchesSegment(r)&&String(getField(r,['SkuTitle'])).trim().toLowerCase()===prod&&mapOldCommitment(getField(r,['BillingPlan']))===type&&mapOldPayment(getField(r,['TermDuration']))===pay);if(!rec&&type==='annual'&&pay==='P1M'){rec=priceList.find(r=>rowMatchesSegment(r)&&String(getField(r,['SkuTitle'])).trim().toLowerCase()===prod&&mapOldCommitment(getField(r,['BillingPlan']))==='monthly'&&mapOldPayment(getField(r,['TermDuration']))==='P1Y');}if(!rec&&type==='3year'&&pay==='P1Y'){rec=priceList.find(r=>rowMatchesSegment(r)&&String(getField(r,['SkuTitle'])).trim().toLowerCase()===prod&&mapOldCommitment(getField(r,['BillingPlan']))==='3year'&&mapOldPayment(getField(r,['TermDuration']))==='P3Y');if(rec)rec.__fallbackAnnualFromP3Y=true;}return rec||null;}
function calculateCostByPayment(rec,row){let cost=parseFloat(getField(rec,['UnitPrice']))||0;const c=row.querySelector('.commitment').value;const p=row.querySelector('.payment').value;if(c==='3year'&&p==='P1Y'&&rec.__fallbackAnnualFromP3Y){cost/=3;}else if(p==='P1M'){if(c==='annual')cost/=12;else if(c==='3year')cost/=36;}return cost;}
function getRecommendedSellPrice(rec,row){let sell=getNumericField(rec,['ERPPrice','ERP Price','MSRP','RetailPrice','CustomerPrice']);const c=row.querySelector('.commitment').value;const p=row.querySelector('.payment').value;if(sell>0&&c==='3year'&&p==='P1Y'&&rec.__fallbackAnnualFromP3Y){sell/=3;}else if(sell>0&&p==='P1M'&&c==='annual'){sell/=12;}else if(sell>0&&p==='P1M'&&c==='3year'){sell/=36;}return sell||0;}
function handleRowChange(row,target){enforceBusinessRules(row);const productChanged=target.classList.contains('product');const routeChanged=target.classList.contains('commitment')||target.classList.contains('payment');const marginChanged=target.classList.contains('margin');const sellChanged=target.classList.contains('sell');const costChanged=target.classList.contains('cost');if(row.dataset.manual==='true'){if(sellChanged||costChanged){const cost=parseFormattedNumber(row.querySelector('.cost').value);const sell=parseFormattedNumber(row.querySelector('.sell').value);if(sell>0)row.querySelector('.margin').value=(((sell-cost)/sell)*100).toFixed(2);}if(marginChanged){const cost=parseFormattedNumber(row.querySelector('.cost').value);const m=Number(row.querySelector('.margin').value)||0;if(cost>0&&m<100)row.querySelector('.sell').value=(cost/(1-m/100)).toFixed(2);}recalcRow(row);updateSummary();return;}if(productChanged||routeChanged){const rec=findProductRecord(row);if(rec){const cost=calculateCostByPayment(rec,row);row.querySelector('.cost').value=cost?cost.toFixed(2):'';const rs=getRecommendedSellPrice(rec,row);if(rs>0){row.querySelector('.sell').value=rs.toFixed(2);row.querySelector('.margin').value=(((rs-cost)/rs)*100).toFixed(2);}else{const m=Number(row.querySelector('.margin').value)||0;if(cost>0&&m<100)row.querySelector('.sell').value=(cost/(1-m/100)).toFixed(2);}}else{row.querySelector('.cost').value='';row.querySelector('.sell').value='';}}if(marginChanged){const cost=parseFormattedNumber(row.querySelector('.cost').value);const m=Number(row.querySelector('.margin').value)||0;if(cost>0&&m<100)row.querySelector('.sell').value=(cost/(1-m/100)).toFixed(2);}if(sellChanged||costChanged){const cost=parseFormattedNumber(row.querySelector('.cost').value);const sell=parseFormattedNumber(row.querySelector('.sell').value);if(sell>0)row.querySelector('.margin').value=(((sell-cost)/sell)*100).toFixed(2);}recalcRow(row);updateSummary();}
function enforceBusinessRules(row){const c=row.querySelector('.commitment').value;const p=row.querySelector('.payment');const cur=p.value;const allowed={monthly:['P1M'],annual:['P1M','P1Y'],'3year':['P1Y','P3Y']}[c]||['P1Y'];const labels={P1M:'חודשי',P1Y:'שנתי',P3Y:'תלת־שנתי'};const defs={monthly:'P1M',annual:'P1Y','3year':'P3Y'};const next=allowed.includes(cur)?cur:defs[c];p.innerHTML='';allowed.forEach(v=>{const o=document.createElement('option');o.value=v;o.textContent=labels[v];p.appendChild(o);});p.value=next;p.disabled=allowed.length===1;}
function recalcRow(row){const qty=parseFormattedNumber(row.querySelector('.qty').value);const cost=parseFormattedNumber(row.querySelector('.cost').value);const sell=parseFormattedNumber(row.querySelector('.sell').value);row.querySelector('.lineTotal').value=formatDisplayNumber((qty*sell),2);const cell=row.querySelector('.checkCell');cell.className='checkCell';if(!row.querySelector('.product').value){cell.textContent='';return;}if(row.dataset.manual==='true'){cell.textContent='✅ שורה ידנית';cell.classList.add('status-ok');return;}if(!findProductRecord(row)){cell.textContent='❌ מק״ט לא נמצא';cell.classList.add('status-danger');}else if(cost&&sell<cost){cell.textContent='❌ מחיר נמוך מהעלות';cell.classList.add('status-danger');}else if(sell>0&&((sell-cost)/sell)*100<5){cell.textContent='⚠️ רווח נמוך';cell.classList.add('status-warning');}else{cell.textContent='✅ תקין';cell.classList.add('status-ok');}}
function toggleManualRow(row){const isManual=row.dataset.manual==='true';row.dataset.manual=isManual?'false':'true';const btn=row.querySelector('.manualBtn');if(row.dataset.manual==='true'){btn.textContent='בטל ידני';btn.classList.add('active');if(!row.querySelector('.cost').value)row.querySelector('.cost').value='0.00';recalcRow(row);}else{btn.textContent='ידני';btn.classList.remove('active');handleRowChange(row,row.querySelector('.product'));}updateSummary();}
function refreshRowNumbers(block){block.querySelectorAll('.sheetBody tr').forEach((r,i)=>r.querySelector('.row-num').textContent=i+1);}
function updateSummary(){const blocks=[...document.querySelectorAll('.quote-block')].filter(b=>b.querySelector('.quoteInclude')?.checked);let rows=[],names=[];blocks.forEach(b=>{names.push(b.querySelector('.quoteTitle')?.value||'ללא שם');rows=rows.concat([...b.querySelectorAll('.sheetBody tr')]);});let ts=0,tc=0;rows.forEach(r=>{const q=parseFormattedNumber(r.querySelector('.qty').value);const sell=parseFormattedNumber(r.querySelector('.sell').value);const cost=parseFormattedNumber(r.querySelector('.cost').value);ts+=q*sell;tc+=q*cost;});const p=ts-tc;const avg=ts>0?p/ts*100:0;document.getElementById('selectedQuoteCount').textContent=`${blocks.length} הצעות נבחרו`;document.getElementById('activeQuoteName').textContent=names.length?names.join(' + '):'-';document.getElementById('totalSell').textContent=money(ts);document.getElementById('totalCost').textContent=money(tc);document.getElementById('totalProfit').textContent=money(p);document.getElementById('avgMargin').textContent=avg.toFixed(2)+'%';}
function deleteSelectedRow(){if(!selectedRow)return;const b=selectedRow.closest('.quote-block');selectedRow.remove();selectedRow=null;refreshRowNumbers(b);updateSummary();}
function deleteQuoteBlock(b){
if(!confirm('האם למחוק את כל ההצעה?')) return;
b.remove();
setActiveBlock(document.querySelector('.quote-block'));
updateSummary();
}
function duplicateQuoteBlock(sourceBlock){
const title=(sourceBlock.querySelector('.quoteTitle')?.value||'הצעת מחיר')+' - עותק';
addQuoteBlock(title);
const newBlock=activeQuoteBlock;
const body=newBlock.querySelector('.sheetBody');
body.innerHTML='';

[...sourceBlock.querySelectorAll('.sheetBody tr')].forEach(srcRow=>{
const item={
product:srcRow.querySelector('.product')?.value||'',
qty:srcRow.querySelector('.qty')?.value||'',
commitment:srcRow.querySelector('.commitment')?.value||'annual',
payment:srcRow.querySelector('.payment')?.value||'P1Y',
cost:srcRow.querySelector('.cost')?.value||'',
margin:srcRow.querySelector('.margin')?.value||'15',
sell:srcRow.querySelector('.sell')?.value||''
};
addRow(item,newBlock);
const newRow=newBlock.querySelector('.sheetBody tr:last-child');
if(srcRow.dataset.manual==='true' && newRow.dataset.manual!=='true'){
toggleManualRow(newRow);
}
});

newBlock.querySelector('.quoteInclude').checked=sourceBlock.querySelector('.quoteInclude').checked;
refreshRowNumbers(newBlock);
updateSummary();
}

function toggleBulkBox(force){const box=document.getElementById('bulkBox');const open=typeof force==='boolean'?force:box.style.display==='none';box.style.display=open?'block':'none';}
function parseBulkLine(line){const clean=String(line||'').trim();if(!clean)return{product:'',qty:1};for(const sep of ['|',TAB,',']){if(clean.includes(sep)){const parts=clean.split(sep).map(x=>x.trim()).filter(Boolean);const qty=Number(parts[parts.length-1]);if(parts.length>=2&&!Number.isNaN(qty))return{product:parts.slice(0,-1).join(' '),qty};}}const i=clean.lastIndexOf(' ');if(i>-1){const product=clean.slice(0,i).trim();const qty=Number(clean.slice(i+1).trim());if(product&&!Number.isNaN(qty))return{product,qty};}return{product:clean,qty:1};}
function importBulkItems(){const b=activeQuoteBlock||document.querySelector('.quote-block');if(!b){alert('אין הצעה פעילה');return;}const text=document.getElementById('bulkText').value.trim();if(!text){alert('לא הודבק תוכן');return;}const lines=text.replaceAll(String.fromCharCode(13),'').split(NL).map(l=>l.trim()).filter(Boolean);const tb=b.querySelector('.sheetBody');[...tb.querySelectorAll('tr')].filter(r=>!r.querySelector('.product').value.trim()).forEach(r=>r.remove());lines.forEach(line=>{const p=parseBulkLine(line);addRow({product:p.product,qty:p.qty},b);const r=b.querySelector('.sheetBody tr:last-child');handleRowChange(r,r.querySelector('.product'));});refreshRowNumbers(b);document.getElementById('bulkText').value='';toggleBulkBox(false);updateSummary();}

function toggleCustomerView(force){
const isCustomer=typeof force==='boolean'?force:!document.body.classList.contains('customer-view');
document.body.classList.toggle('customer-view',isCustomer);
const btn=document.getElementById('customerViewToggle');
if(btn){
btn.textContent=isCustomer?'בטל תצוגת לקוח':'תצוגת לקוח';
btn.classList.toggle('active',isCustomer);
}
}

function parseFormattedNumber(value){return Number(String(value||'').replace(/,/g,'').replace(/[$\s]/g,''))||0;}
function formatDisplayNumber(value,decimals=2){const num=parseFormattedNumber(value);return num.toLocaleString('en-US',{minimumFractionDigits:decimals,maximumFractionDigits:decimals});}
function attachNumberFormatting(row){
['qty','cost','sell'].forEach(cls=>{
const input=row.querySelector('.'+cls);
if(!input)return;
input.addEventListener('focus',()=>{input.value=String(input.value||'').replace(/,/g,'');});
input.addEventListener('blur',()=>{
const decimals=cls==='qty'?0:2;
input.value=formatDisplayNumber(input.value,decimals);
});
});
}

function parseMoneyInput(v){const cleaned=String(v||'').replace(/[$,\s]/g,'');const n=Number(cleaned);return Number.isNaN(n)?0:n;}
function handleSheetPaste(e){const t=e.target;if(!t.classList||(!t.classList.contains('product')&&!t.classList.contains('qty')&&!t.classList.contains('sell')))return;const text=(e.clipboardData||window.clipboardData).getData('text');const vals=text.replaceAll(String.fromCharCode(13),'').split(NL).map(v=>v.trim()).filter(Boolean);if(vals.length<=1)return;e.preventDefault();const start=t.closest('tr');const block=start.closest('.quote-block');const tb=block.querySelector('.sheetBody');const rows=Array.from(tb.querySelectorAll('tr'));const idx=rows.indexOf(start);let cls='qty';if(t.classList.contains('product'))cls='product';else if(t.classList.contains('sell'))cls='sell';vals.forEach((v,i)=>{let row=rows[idx+i];if(!row){addRow({},block);row=tb.querySelector('tr:last-child');rows.push(row);}const inp=row.querySelector('.'+cls);inp.value=cls==='sell'?parseMoneyInput(v):v;handleRowChange(row,inp);});refreshRowNumbers(block);updateSummary();}
function getQuoteData(){return{customerName:document.getElementById('customerName').value,quoteNumber:document.getElementById('quoteNumber').value,quoteDate:document.getElementById('quoteDate').value,quoteModel:document.getElementById('quoteModel').value,quoteBlocks:[...document.querySelectorAll('.quote-block')].map(b=>({title:b.querySelector('.quoteTitle').value,includeInSummary:b.querySelector('.quoteInclude')?.checked||false,items:[...b.querySelectorAll('.sheetBody tr')].map(r=>({product:r.querySelector('.product').value,qty:parseFormattedNumber(r.querySelector('.qty').value),commitment:r.querySelector('.commitment').value,payment:r.querySelector('.payment').value,cost:parseFormattedNumber(r.querySelector('.cost').value),margin:parseFormattedNumber(r.querySelector('.margin').value),sell:parseFormattedNumber(r.querySelector('.sell').value),lineTotal:parseFormattedNumber(r.querySelector('.lineTotal').value),manual:r.dataset.manual==='true'}))}))};}
function loadQuoteData(d){document.getElementById('customerName').value=d.customerName||'';document.getElementById('quoteNumber').value=d.quoteNumber||'';document.getElementById('quoteDate').value=d.quoteDate||'';document.getElementById('quoteModel').value=d.quoteModel||'התחייבות שנתית';document.getElementById('quotesContainer').innerHTML='';(d.quoteBlocks||[]).forEach(bd=>{addQuoteBlock(bd.title||'הצעת מחיר');const b=activeQuoteBlock;b.querySelector('.quoteInclude').checked=bd.includeInSummary!==false;b.querySelector('.sheetBody').innerHTML='';(bd.items||[]).forEach(item=>{addRow(item,b);const row=b.querySelector('.sheetBody tr:last-child');if(item.manual)toggleManualRow(row);});refreshRowNumbers(b);});if(!d.quoteBlocks||d.quoteBlocks.length===0)addQuoteBlock('הצעת מחיר');updateSummary();}
async function saveQuoteData(){try{const d=getQuoteData();const fileName=`${d.customerName||'customer'}-${d.quoteNumber||'quote'}-data.json`.replace(/[\\/:*?"<>|]/g,'-');setStatus('מכין קובץ Data לשמירה...',true);downloadFile(fileName,JSON.stringify(d,null,2),'application/json');setStatus('קובץ Data נשמר / נשלח להורדה',true);}catch(err){console.error(err);alert('שמירת קובץ Data נכשלה');setStatus('שמירת קובץ Data נכשלה',false);}}
function handleQuoteDataFile(e){const f=e.target.files[0];if(!f)return;const r=new FileReader();r.onload=()=>{try{loadQuoteData(JSON.parse(r.result));setStatus(`נפתח קובץ Data: ${f.name}`,true);}catch(err){console.error(err);alert('קובץ Data לא תקין');}};r.readAsText(f);}
function handlePriceFile(e){const f=e.target.files[0];if(!f)return;const r=new FileReader();r.onload=async()=>{try{if(f.name.toLowerCase().endsWith('.csv')){const parsed=Papa.parse(r.result,{header:true,skipEmptyLines:true});if(parsed.errors&&parsed.errors.length)console.warn('CSV parse warnings:',parsed.errors);priceList=normalizePriceListRows(parsed.data);}else{const wb=XLSX.read(new Uint8Array(r.result),{type:'array'});priceList=normalizePriceListRows(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''}));}updateSegmentOptions();updateProductOptions();await saveStoredPriceList(f.name);document.querySelectorAll('.sheetBody tr').forEach(row=>{const p=row.querySelector('.product');if(p&&p.value.trim())handleRowChange(row,p);});}catch(err){console.error(err);alert('לא הצלחתי לקרוא או לשמור את קובץ המחירון');setStatus('טעינת המחירון נכשלה',false);}};f.name.toLowerCase().endsWith('.csv')?r.readAsText(f):r.readAsArrayBuffer(f);}
function collectCustomerRows(scopeBlock=null){const blocks=scopeBlock?[scopeBlock]:[...document.querySelectorAll('.quote-block')].filter(b=>b.querySelector('.quoteInclude')?.checked);const rows=[];blocks.forEach(block=>{[...block.querySelectorAll('.sheetBody tr')].forEach(row=>{const product=row.querySelector('.product')?.value||'';if(!product.trim())return;rows.push({product,qty:row.querySelector('.qty')?.value||'0',cost:row.querySelector('.cost')?.value||'0',sell:row.querySelector('.sell')?.value||'0',total:row.querySelector('.lineTotal')?.value||'0',commitmentText:row.querySelector('.commitment')?.selectedOptions?.[0]?.text||'',paymentText:row.querySelector('.payment')?.selectedOptions?.[0]?.text||''});});});return rows;}
function buildCustomerCopyText(rows){
const groups={};
rows.forEach(r=>{
const key=(r.commitmentText||'')+'|'+(r.paymentText||'');
(groups[key] ||= []).push(r);
});
let html='';
let text='';
Object.entries(groups).forEach(([key,items])=>{
const first=items[0];
const title=`מודל התחייבות: ${first.commitmentText} בתשלום ${first.paymentText}`;
html+=`<div style="font-weight:bold;margin:8px 0">${title}</div>`;
const htmlRows=items.map(r=>`<tr><td style="padding-right:10px;text-align:right;direction:ltr">${escapeHtml(r.product)}</td><td style="text-align:center">${escapeHtml(r.qty)}</td>${copyCurrencyCell(r.sell)}${copyCurrencyCell(r.total)}</tr>`).join('');
html+=`<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px;direction:rtl;min-width:700px"><thead><tr style="background:#5b9bd5;color:white;font-weight:bold;text-align:center"><th style="min-width:320px">שם הרישוי</th><th>כמות</th><th>עלות יח'</th><th>סה"כ עלות</th></tr></thead><tbody>${htmlRows}</tbody></table><br>`;
text+=title+NL;
text+=['שם הרישוי','כמות',"עלות יח'",'סה"כ עלות'].join(TAB)+NL;
text+=items.map(r=>[r.product,r.qty,r.sell,r.total].join(TAB)).join(NL)+NL+NL;
});
return{html,text};
}
async function copyCustomerTable(scopeBlock=null){const data=buildCustomerCopyText(collectCustomerRows(scopeBlock));copyHtmlToClipboard(data.html,data.text,'טבלת הלקוח הועתקה ללוח');}
function buildInternalCopyText(rows){
const groups={};
rows.forEach(r=>{
const key=(r.commitmentText||'')+'|'+(r.paymentText||'');
(groups[key] ||= []).push(r);
});
let html='';
let text='';
Object.entries(groups).forEach(([key,items])=>{
const first=items[0];
const title=`מודל התחייבות: ${first.commitmentText} בתשלום ${first.paymentText}`;
html+=`<div style="font-weight:bold;margin:8px 0">${title}</div>`;
const htmlRows=items.map(r=>`<tr><td style="padding-right:10px;text-align:right;direction:ltr">${escapeHtml(r.product)}</td><td style="text-align:center">${escapeHtml(r.qty)}</td>${copyCurrencyCell(r.cost)}${copyCurrencyCell(r.sell)}</tr>`).join('');
html+=`<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px;direction:rtl;min-width:700px"><thead><tr style="background:#5b9bd5;color:white;font-weight:bold;text-align:center"><th style="min-width:320px">שם הרישוי</th><th>כמות</th><th>עלות</th><th>מחיר מכירה</th></tr></thead><tbody>${htmlRows}</tbody></table><br>`;
text+=title+NL;
text+=['שם הרישוי','כמות','עלות','מחיר מכירה'].join(TAB)+NL;
text+=items.map(r=>[r.product,r.qty,r.cost,r.sell].join(TAB)).join(NL)+NL+NL;
});
return{html,text};
}
async function copyInternalTable(scopeBlock=null){const data=buildInternalCopyText(collectCustomerRows(scopeBlock));copyHtmlToClipboard(data.html,data.text,'טבלה פנימית הועתקה ללוח');}
function copyHtmlToClipboard(html,text,msg){try{const container=document.createElement('div');container.innerHTML=html;container.style.position='fixed';container.style.left='-9999px';document.body.appendChild(container);const range=document.createRange();range.selectNode(container);const selection=window.getSelection();selection.removeAllRanges();selection.addRange(range);const success=document.execCommand('copy');selection.removeAllRanges();document.body.removeChild(container);if(success){alert(msg);return;}}catch(err){console.warn(err);}fallbackCopyText(text);}
function fallbackCopyText(text){const ta=document.createElement('textarea');ta.value=text;ta.style.position='fixed';ta.style.opacity='0';document.body.appendChild(ta);ta.select();document.execCommand('copy');document.body.removeChild(ta);alert('הטבלה הועתקה ללוח');}
function copyCurrencyCell(value){return `<td style="text-align:center;mso-number-format:&quot;$&quot;#,##0.00">${escapeHtml(value||'0')}</td>`;}
function exportCurrencyCell(value){return `<td style="mso-number-format:&quot;$&quot;#,##0.00">${escapeHtml(value||'0')}</td>`;}
function exportPercentCell(value){const n=(Number(value)||0)/100;return `<td style="mso-number-format:0.00%">${n}</td>`;}


// ===== Excel export (.xlsx) =====
function getExcelExportBlocks(){
  const blocks=[...document.querySelectorAll('.quote-block')].filter(b=>b.querySelector('.quoteInclude')?.checked);
  if(!blocks.length){alert('אין הצעות מסומנות לייצוא');return [];} 
  return blocks;
}

function getExcelModelKey(commitment,payment){
  if(commitment==='monthly'&&payment==='P1M')return 'monthlyMonthly';
  if(commitment==='annual'&&payment==='P1M')return 'annualMonthly';
  if(commitment==='annual'&&payment==='P1Y')return 'annualAnnual';
  if(commitment==='3year'&&payment==='P1Y')return 'triennialAnnual';
  return '';
}

function collectExcelGroups(blocks){
  const groups={monthlyMonthly:[],annualMonthly:[],annualAnnual:[],triennialAnnual:[]};
  const unsupported=[];
  blocks.forEach(block=>{
    const blockTitle=(block.querySelector('.quoteTitle')?.value||'הצעה').trim();
    [...block.querySelectorAll('.sheetBody tr')].forEach(row=>{
      const product=(row.querySelector('.product')?.value||'').trim();
      if(!product)return;
      const commitment=row.querySelector('.commitment')?.value||'';
      const payment=row.querySelector('.payment')?.value||'';
      const key=getExcelModelKey(commitment,payment);
      if(!key){unsupported.push(`${blockTitle}: ${product} (${commitment} / ${payment})`);return;}
      groups[key].push({
        product,
        qty:parseFormattedNumber(row.querySelector('.qty')?.value||'0'),
        cost:parseFormattedNumber(row.querySelector('.cost')?.value||'0'),
        sell:parseFormattedNumber(row.querySelector('.sell')?.value||'0')
      });
    });
  });
  return{groups,unsupported};
}

function safeExcelFileName(name){
  return String(name||'').trim().replace(/[\\/:*?"<>|]/g,'-');
}

function excelThinBorder(){
  return{
    top:{style:'thin',color:{argb:'FF666666'}},
    bottom:{style:'thin',color:{argb:'FF666666'}},
    left:{style:'thin',color:{argb:'FF666666'}},
    right:{style:'thin',color:{argb:'FF666666'}}
  };
}

function styleExcelTitle(sheet,row){
  sheet.getRow(row).height=22;
  for(let col=1;col<=7;col++){
    const c=sheet.getCell(row,col);
    c.font={name:'Arial',size:11,bold:true};
    c.alignment={horizontal:'right',vertical:'middle',readingOrder:2};
  }
}

function styleExcelHeader(sheet,row){
  sheet.getRow(row).height=34;
  for(let col=1;col<=7;col++){
    const c=sheet.getCell(row,col);
    c.font={name:'Arial',size:11,bold:true,color:{argb:'FFFFFFFF'}};
    c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF000000'}};
    c.alignment={horizontal:'center',vertical:'middle',wrapText:true,readingOrder:2};
    c.border=excelThinBorder();
  }
}

function styleExcelDataRow(sheet,row){
  sheet.getRow(row).height=20;
  for(let col=1;col<=7;col++){
    const c=sheet.getCell(row,col);
    c.font={name:'Arial',size:10};
    c.alignment={horizontal:col===1?'right':'center',vertical:'middle',readingOrder:col===1?2:0};
    c.border=excelThinBorder();
  }
}

function styleExcelSummary(sheet,row){
  sheet.getCell(row,5).font={name:'Arial',size:11};
  sheet.getCell(row,5).alignment={horizontal:'right',vertical:'middle',readingOrder:2};
  sheet.getCell(row,6).font={name:'Arial',size:11};
  sheet.getCell(row,6).alignment={horizontal:'center',vertical:'middle'};
}

async function exportExcel(){
  try{
    const blocks=getExcelExportBlocks();
    if(!blocks.length)return;
    if(typeof ExcelJS==='undefined'){
      alert('ספריית יצירת Excel לא נטענה. ודא שיש חיבור לאינטרנט ונסה שוב.');
      return;
    }

    const {groups,unsupported}=collectExcelGroups(blocks);
    if(unsupported.length){
      alert('לא ניתן להפיק Excel: קיימות שורות במודל התחייבות שאינו נתמך:\n\n'+unsupported.join('\n'));
      return;
    }

    const modelOrder=['triennialAnnual','annualAnnual','annualMonthly','monthlyMonthly'];
    const activeModels=modelOrder.filter(key=>groups[key].length>0);
    if(!activeModels.length){alert('אין מוצרים בהצעות שסומנו.');return;}

    setStatus('מפיק קובץ Excel...',true);
    const workbook=new ExcelJS.Workbook();
    workbook.creator='Quote App';
    workbook.calcProperties.fullCalcOnLoad=true;

    const sheet=workbook.addWorksheet('הצעת מחיר',{views:[{rightToLeft:true}]});
    sheet.views=[{rightToLeft:true}];
    sheet.properties.defaultRowHeight=18;
    sheet.pageSetup={orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0};
    sheet.pageSetup.margins={left:0.25,right:0.25,top:0.5,bottom:0.5,header:0.2,footer:0.2};

    const widths=[34,13,15,17,16,19,12];
    widths.forEach((width,i)=>sheet.getColumn(i+1).width=width);

    const customer=(document.getElementById('customerName').value||'').trim();
    const quote=(document.getElementById('quoteNumber').value||'').trim();

    sheet.mergeCells('A1:G1');
    sheet.getCell('A1').value=customer?`הצעת מחיר – ${customer}`:'הצעת מחיר';
    sheet.getCell('A1').font={name:'Arial',size:16,bold:true};
    sheet.getCell('A1').alignment={horizontal:'center',vertical:'middle',readingOrder:2};
    sheet.getRow(1).height=28;

    const titles={
      triennialAnnual:'סוג התחייבות: תלת שנתית - תשלום שנתי',
      annualAnnual:'סוג התחייבות: שנתי - בתשלום מראש',
      annualMonthly:'סוג התחייבות: שנתי - בתשלום חודשי',
      monthlyMonthly:'סוג התחייבות: חודשי - בתשלום חודשי'
    };
    const isMonthly={annualMonthly:true,monthlyMonthly:true};

    let row=4;
    const modelSummaryRows={};

    activeModels.forEach(key=>{
      const period=isMonthly[key]?'חודש':'שנה';

      sheet.mergeCells(row,1,row,7);
      sheet.getCell(row,1).value=titles[key];
      styleExcelTitle(sheet,row);
      row++;

      sheet.getRow(row).values=[
        'שם המוצר',
        'כמות',
        `עלות יוביטק\nליח\' ל${period} $`,
        `סה"כ עלות\nל${period} $`,
        `עלות לקוח\nליח\' ל${period} $`,
        `סה"כ עלות\nלקוח ל${period} $`,
        'רווח ליח\''
      ];
      styleExcelHeader(sheet,row);
      row++;

      const dataStart=row;
      groups[key].forEach(item=>{
        sheet.getCell(row,1).value=item.product;
        sheet.getCell(row,2).value=item.qty;
        sheet.getCell(row,3).value=item.cost;
        sheet.getCell(row,4).value={formula:`B${row}*C${row}`};
        sheet.getCell(row,5).value=item.sell;
        sheet.getCell(row,6).value={formula:`B${row}*E${row}`};
        sheet.getCell(row,7).value={formula:`IFERROR((E${row}-C${row})/E${row},0)`};
        styleExcelDataRow(sheet,row);
        sheet.getCell(row,2).numFmt='#,##0';
        for(const col of [3,4,5,6])sheet.getCell(row,col).numFmt='$#,##0.00';
        sheet.getCell(row,7).numFmt='0.00%';
        row++;
      });
      const dataEnd=row-1;

      row++;
      const summaryStart=row;
      sheet.getCell(row,5).value=`סה"כ עלות לקוח ל${period}`;
      sheet.getCell(row,6).value={formula:`SUM(F${dataStart}:F${dataEnd})`};
      sheet.getCell(row+1,5).value=`סה"כ עלות יוביטק ל${period}`;
      sheet.getCell(row+1,6).value={formula:`SUM(D${dataStart}:D${dataEnd})`};
      sheet.getCell(row+2,5).value=`סה"כ רווח ל${period}`;
      sheet.getCell(row+2,6).value={formula:`F${row}-F${row+1}`};
      for(let r=row;r<=row+2;r++){
        styleExcelSummary(sheet,r);
        sheet.getCell(r,6).numFmt='$#,##0.00';
      }
      modelSummaryRows[key]=summaryStart;
      row+=4;
    });

    if(activeModels.length>1){
      sheet.mergeCells(row,1,row,7);
      sheet.getCell(row,1).value='סיכום כולל';
      styleExcelTitle(sheet,row);
      row++;

      const annualRefs=['annualAnnual','triennialAnnual'].filter(k=>modelSummaryRows[k]).map(k=>`F${modelSummaryRows[k]}`);
      const monthlyRefs=['annualMonthly','monthlyMonthly'].filter(k=>modelSummaryRows[k]).map(k=>`F${modelSummaryRows[k]}`);

      sheet.getCell(row,1).value='סה"כ עלויות שנתיות';
      sheet.getCell(row,2).value=annualRefs.length?{formula:annualRefs.join('+')}:0;
      sheet.getCell(row+1,1).value='סה"כ עלויות חודשיות';
      sheet.getCell(row+1,2).value=monthlyRefs.length?{formula:monthlyRefs.join('+')}:0;
      for(let r=row;r<=row+1;r++){
        sheet.getCell(r,1).font={name:'Arial',size:11};
        sheet.getCell(r,1).alignment={horizontal:'right',vertical:'middle',readingOrder:2};
        sheet.getCell(r,2).alignment={horizontal:'center',vertical:'middle'};
        sheet.getCell(r,2).numFmt='$#,##0.00';
      }
    }

    const defaultName=safeExcelFileName(`${customer||'quote'}-${quote||''}`)||'quote';
    let fileName=prompt('הזן שם קובץ Excel',defaultName);
    if(fileName===null){setStatus('הפקת Excel בוטלה על ידי המשתמש',false);return;}
    fileName=safeExcelFileName(fileName)||defaultName;
    if(!fileName.toLowerCase().endsWith('.xlsx'))fileName+='.xlsx';

    const output=await workbook.xlsx.writeBuffer();
    downloadBlob(fileName,new Blob([output],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    setStatus(`קובץ Excel נוצר: ${fileName}`,true);
  }catch(err){
    console.error('Excel export failed',err);
    alert('יצירת קובץ Excel נכשלה. בדוק את Console לקבלת פרטי השגיאה.');
    setStatus('יצירת Excel נכשלה',false);
  }
}

// ===== Word quote export =====
const WORD_TEMPLATE_URL='./templates/CSP-Template-App-v4.docx';

async function loadWordTemplate(){
  const response=await fetch(WORD_TEMPLATE_URL,{cache:'no-store'});
  if(!response.ok)throw new Error(`לא ניתן לטעון את טמפלט ה-Word (${response.status})`);
  return new Uint8Array(await response.arrayBuffer());
}

function formatWordMoney(value){
  const n=parseFormattedNumber(value);
  return n.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
}

function collectWordQuoteRows(block){
  const groups={
    monthlyMonthly:[],
    annualMonthly:[],
    annualAnnual:[],
    triennialAnnual:[]
  };
  const groupTotals={
    monthlyMonthly:0,
    annualMonthly:0,
    annualAnnual:0,
    triennialAnnual:0
  };
  const unsupported=[];
  [...block.querySelectorAll('.sheetBody tr')].forEach(row=>{
    const product=(row.querySelector('.product')?.value||'').trim();
    if(!product)return;
    const commitment=row.querySelector('.commitment')?.value||'';
    const payment=row.querySelector('.payment')?.value||'';
    let key='';
    if(commitment==='monthly'&&payment==='P1M')key='monthlyMonthly';
    else if(commitment==='annual'&&payment==='P1M')key='annualMonthly';
    else if(commitment==='annual'&&payment==='P1Y')key='annualAnnual';
    else if(commitment==='3year'&&payment==='P1Y')key='triennialAnnual';
    else {unsupported.push(`${product} (${commitment} / ${payment})`);return;}
    const qty=parseFormattedNumber(row.querySelector('.qty')?.value||'0');
    const sell=parseFormattedNumber(row.querySelector('.sell')?.value||'0');
    const lineTotal=qty*sell;
    groupTotals[key]+=lineTotal;
    groups[key].push({
      row:groups[key].length+1,
      product,
      qty:qty.toLocaleString('en-US',{maximumFractionDigits:0}),
      unitPrice:formatWordMoney(sell),
      total:formatWordMoney(lineTotal)
    });
  });
  return{groups,groupTotals,unsupported};
}

function getWordExportBlocks(){
  const selected=[...document.querySelectorAll('.quote-block')].filter(b=>b.querySelector('.quoteInclude')?.checked);
  if(selected.length===0){alert('יש לסמן לפחות הצעה / אופציה אחת להפקת Word.');return [];}
  return selected;
}

function downloadBlob(filename,blob){
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a');
  a.href=url;a.download=filename;a.style.display='none';
  document.body.appendChild(a);a.click();
  setTimeout(()=>{document.body.removeChild(a);URL.revokeObjectURL(url);},250);
}

async function exportWordQuote(){
  try{
    const blocks=getWordExportBlocks();
    if(!blocks.length)return;
    if(typeof PizZip==='undefined'||(typeof window.docxtemplater==='undefined'&&typeof window.Docxtemplater==='undefined')){
      alert('ספריית יצירת Word לא נטענה. ודא שיש חיבור לאינטרנט ונסה שוב.');
      return;
    }

    // Each selected quote block is kept as a separate section in the Word file.
    // If two quote blocks use the same commitment/payment model, the template loop
    // renders the same model table twice, once for each quote block.
    const sections={
      monthlyMonthly:[],
      annualMonthly:[],
      annualAnnual:[],
      triennialAnnual:[]
    };
    const combinedTotals={
      monthlyMonthly:0,
      annualMonthly:0,
      annualAnnual:0,
      triennialAnnual:0
    };
    const activeModels=new Set();
    const unsupported=[];
    let totalRows=0;

    blocks.forEach((block,blockIndex)=>{
      const blockTitle=(block.querySelector('.quoteTitle')?.value||`הצעה ${blockIndex+1}`).trim();
      const {groups,groupTotals,unsupported:blockUnsupported}=collectWordQuoteRows(block);
      blockUnsupported.forEach(item=>unsupported.push(`${blockTitle}: ${item}`));

      Object.keys(sections).forEach(key=>{
        if(!groups[key].length)return;
        activeModels.add(key);
        totalRows+=groups[key].length;
        combinedTotals[key]+=groupTotals[key];
        sections[key].push({
          quoteTitle:blockTitle,
          [key]:groups[key],
          [`${key}TotalRow`]:[{value:'$'+formatWordMoney(groupTotals[key])}]
        });
      });
    });

    if(unsupported.length){
      alert('לא ניתן להפיק Word: קיימות שורות במודל התחייבות שאינו נתמך בטמפלט:\n\n'+unsupported.join('\n'));
      return;
    }
    if(!totalRows){alert('אין מוצרים בהצעות שסומנו.');return;}

    const renderData={
      showMonthlyMonthly:sections.monthlyMonthly,
      showAnnualMonthly:sections.annualMonthly,
      showAnnualAnnual:sections.annualAnnual,
      showTriennialAnnual:sections.triennialAnnual
    };

    // Combined summary is shown only when more than one distinct commitment/payment model exists.
    const annualUpfrontTotal=combinedTotals.annualAnnual+combinedTotals.triennialAnnual;
    const monthlyBillingTotal=combinedTotals.monthlyMonthly+combinedTotals.annualMonthly;
    renderData.overallSummary=activeModels.size>1?[{
      annualSummary:annualUpfrontTotal>0?[{value:'$'+formatWordMoney(annualUpfrontTotal)}]:[],
      monthlySummary:monthlyBillingTotal>0?[{value:'$'+formatWordMoney(monthlyBillingTotal)}]:[]
    }]:[];

    setStatus(`מפיק מסמך Word עבור ${blocks.length} הצעות...`,true);
    const templateBytes=await loadWordTemplate();
    const zip=new PizZip(templateBytes);
    const DocxCtor=window.docxtemplater||window.Docxtemplater;
    const doc=new DocxCtor(zip,{paragraphLoop:true,linebreaks:true});
    doc.render(renderData);
    const blob=doc.getZip().generate({
      type:'blob',
      mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
    const customer=(document.getElementById('customerName').value||'customer').trim();
    const quote=(document.getElementById('quoteNumber').value||'quote').trim();
    const defaultName=`${customer}-${quote}`.replace(/[\/:*?"<>|]/g,'-');
    const requestedName=prompt('הזן שם לקובץ ה-Word',defaultName);
    if(requestedName===null){
      setStatus('הפקת Word בוטלה על ידי המשתמש',false);
      return;
    }
    let cleanName=String(requestedName).trim().replace(/[\/:*?"<>|]/g,'-');
    if(!cleanName)cleanName=defaultName||'Microsoft-Quote';
    if(!cleanName.toLowerCase().endsWith('.docx'))cleanName+='.docx';
    downloadBlob(cleanName,blob);
    setStatus(`קובץ Word נוצר: ${cleanName} (${blocks.length} הצעות)`,true);
  }catch(err){
    console.error('Word export failed',err);
    let msg='יצירת קובץ Word נכשלה.';
    if(location.protocol==='file:')msg+='\n\nבמבנה החדש יש להפעיל את האפליקציה דרך שרת מקומי (למשל Live Server ב-VS Code) או דרך GitHub/Azure hosting, ולא בפתיחה ישירה של index.html.';
    if(err?.properties?.errors?.length)msg+='\n'+err.properties.errors.map(e=>e.properties?.explanation||e.message).join('\n');
    alert(msg);
    setStatus('יצירת Word נכשלה',false);
  }
}

function downloadFile(filename,content,type){const blob=new Blob([content],{type});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=filename;a.style.display='none';document.body.appendChild(a);a.click();setTimeout(()=>{document.body.removeChild(a);URL.revokeObjectURL(url);},250);}
function escapeHtml(v){return String(v).replace(/[&<>'"]/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[ch]));}
