/* Patch worksheet XML inside the original XLSX package. Private samples are never bundled. */
(function(root){
'use strict';
const parse=s=>{const d=new DOMParser().parseFromString(s,'application/xml');if(d.getElementsByTagName('parsererror').length)throw Error('樣板 XML 無法解析');return d;};
const list=(d,n)=>Array.from(d.getElementsByTagNameNS('*',n));
const text=d=>new XMLSerializer().serializeToString(d);
const col=a=>a.replace(/\d+$/,'');
function setCell(d,row,address,v,formula){
 let c=list(row,'c').find(c=>c.getAttribute('r')===address);if(!c){c=d.createElementNS(d.documentElement.namespaceURI,'c');c.setAttribute('r',address);row.appendChild(c);}
 c.removeAttribute('t');while(c.firstChild)c.removeChild(c.firstChild);
 const node=(tag,t)=>{const el=d.createElementNS(d.documentElement.namespaceURI,tag);el.textContent=String(t);c.appendChild(el);return el;};
 if(formula){node('f',formula);if(typeof v!=='number')c.setAttribute('t','str');node('v',v??'');return;}
 if(v===''||v==null)return;
 if(typeof v==='number'){node('v',v);return;}
 c.setAttribute('t','inlineStr');const is=node('is',''),t=d.createElementNS(d.documentElement.namespaceURI,'t');t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');t.textContent=String(v);is.appendChild(t);
}
function setStatusCell(d,row,address,v){
 const existed=list(row,'c').some(c=>c.getAttribute('r')===address);
 setCell(d,row,address,v);
 if(!existed){
  const c=list(row,'c').find(x=>x.getAttribute('r')===address),index=XLSX.utils.decode_cell(address).c+1;
  const column=list(d,'col').find(x=>Number(x.getAttribute('min'))<=index&&Number(x.getAttribute('max'))>=index);
  const style=row.getAttribute('s')??column?.getAttribute('style');if(style!=null)c.setAttribute('s',style);
 }
}
function shift(formula,delta){
 // Only shift row references outside quoted strings; absolute rows remain fixed.
 return formula.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((s,i)=>i%2?s:s.replace(/(?<![A-Za-z0-9_.])(\$?[A-Z]{1,3})(\$?)([1-9]\d*)\b/g,(m,c,a,r)=>a?m:c+(Number(r)+delta))).join('');
}
async function fill(bytes,plans,type,summary){
 const zip=await JSZip.loadAsync(bytes),wb=XLSX.read(bytes,{type:'array',cellFormula:true,cellNF:true});
 const book=parse(await zip.file('xl/workbook.xml').async('string')),rels=parse(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
 const paths=new Map(list(rels,'Relationship').map(r=>[r.getAttribute('Id'),r.getAttribute('Target')]));
 const targets=list(book,'sheet').map(s=>{let path=paths.get(s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id'));path=path.startsWith('/')?path.slice(1):'xl/'+path.replace(/^\.\//,'');return {name:s.getAttribute('name'),path};});
 // Older saved Data Shipping templates call the verified AWB mapping sheet
 // Sheet4 and omit the AWB lookup from the second FC sheet. Upgrade that
 // specific layout in the generated copy, never the saved source workbook.
 const oldAwb=type==='data'&&!wb.Sheets.AWB&&wb.Sheets.Sheet4;
 const awbHeaders=oldAwb?XLSX.utils.sheet_to_json(oldAwb,{header:1,raw:false,defval:''})[0]||[]:[];
 const upgradeAwb=!!oldAwb&&NBYEngine.key(awbHeaders[0])==='ORDERNUMBER'&&NBYEngine.key(awbHeaders[1])==='CONSOLIDATIONSHIPMENTID';
 if(upgradeAwb){
  const sheets=list(book,'sheet'),node=sheets.find(s=>s.getAttribute('name')==='Sheet4');node.setAttribute('name','AWB');
  // Keep local defined names associated with their original sheets when
  // restoring the verified five-sheet order.
  const order=['Export_WorkOrders','Export_WorkOrders (2)','ZRSD1019','MB52','AWB'];
  if(sheets.length===order.length&&order.every(name=>sheets.some(s=>s.getAttribute('name')===name))){const old=sheets.map(s=>s.getAttribute('name'));for(const n of list(book,'definedName'))if(n.hasAttribute('localSheetId')){const index=Number(n.getAttribute('localSheetId'));if(!Number.isInteger(index)||!old[index])throw Error('無法安全更新工作表名稱範圍');n.setAttribute('localSheetId',String(order.indexOf(old[index])));}for(const view of list(book,'workbookView'))if(view.hasAttribute('activeTab')){const index=Number(view.getAttribute('activeTab'));if(Number.isInteger(index)&&old[index])view.setAttribute('activeTab',String(order.indexOf(old[index])));}const parent=node.parentNode;for(const name of order)parent.appendChild(sheets.find(s=>s.getAttribute('name')===name));}
 }
 const matched=new Set();let count=0;
 for(const target of targets){
  const sheet=wb.Sheets[target.name],grid=XLSX.utils.sheet_to_json(sheet,{header:1,raw:false,defval:''});
  const headerAt=grid.findIndex(row=>row.some(x=>NBYEngine.key(x)==='WORK ORDER NBR')||row.some(x=>NBYEngine.key(x)==='CUSTOMER REFERENCE')||row.some(x=>NBYEngine.key(x)==='ORDERNUMBER')||row.some(x=>NBYEngine.key(x)==='SD DOCUMENT'));
  if(type==='status')continue;
  if(headerAt<0)continue;
  const heads=grid[headerAt],keys=heads.map(NBYEngine.key),kind=keys.includes('WORK ORDER NBR')?'fc':keys.includes('CUSTOMER REFERENCE')?'sap':keys.includes('ORDERNUMBER')?'awb':keys.includes('SD DOCUMENT')&&keys.includes('MATERIAL')?'stock':'';
  const extendAwb=upgradeAwb&&kind==='awb'&&heads.length===2;
  if(extendAwb)heads.push('TrackingNumber','Shipdate','OrderNumber');
  const plan=plans.find(p=>p.kind===kind);if(!plan)continue;
  const d=parse(await zip.file(target.path).async('string')),sd=list(d,'sheetData')[0],allRows=list(sd,'row'),start=headerAt+2;
  const body=allRows.filter(r=>Number(r.getAttribute('r'))>=start);let model=body[0];
  if(extendAwb){const header=allRows.find(r=>Number(r.getAttribute('r'))===headerAt+1),base=header&&list(header,'c')[1];if(!header||!base)throw Error('AWB 樣板缺少欄位格式');for(let j=2;j<heads.length;j++){const address=XLSX.utils.encode_col(j)+(headerAt+1),cell=base.cloneNode(true);cell.setAttribute('r',address);header.appendChild(cell);setCell(d,header,address,heads[j]);}}
  if(!model&&plan.rows.length===0){if(extendAwb){const dim=list(d,'dimension')[0];if(dim)dim.setAttribute('ref','A1:E'+(headerAt+1));zip.file(target.path,text(d));}matched.add(kind);count++;continue;}
  if(!model&&extendAwb){model=d.createElementNS(d.documentElement.namespaceURI,'row');model.setAttribute('r',String(start));}
  if(!model)throw Error(target.name+' 缺少資料列樣式');
  if(list(d,'tablePart').length)throw Error(target.name+' 含 Excel Table，需先確認表格範圍');
  if(list(d,'mergeCell').some(c=>Number(c.getAttribute('ref').split(':')[1]?.replace(/\D/g,'')||0)>=start))throw Error(target.name+' 資料區有合併儲存格，需確認樣板');
  // FC templates must have a recognizable work-order value on each existing body row.
  const keyCol=keys.indexOf(kind==='fc'?'WORK ORDER NBR':kind==='sap'?'CUSTOMER REFERENCE':kind==='awb'?'ORDERNUMBER':'SD DOCUMENT');
  if(kind==='fc'&&grid.slice(start-1).some(r=>r.some(Boolean)&&!String(r[keyCol]??'').trim()))throw Error(target.name+' 資料區含備註或小計，需確認範圍');
  const originalRows=new Map(body.map(r=>[Number(r.getAttribute('r')),r.cloneNode(true)]));
  body.forEach(r=>sd.removeChild(r));
  const seen={};const headers=heads.map((h,i)=>{const k=String(h||`欄位${i+1}`).trim(),n=seen[k]||0;seen[k]=n+1;return n?`${k}.${n}`:k;});
  for(let i=0;i<plan.rows.length;i++){
   const rowNum=start+i,templateRow=originalRows.get(rowNum)||model,row=templateRow.cloneNode(true),oldNum=Number(templateRow.getAttribute('r'));row.setAttribute('r',rowNum);
   for(const c of list(row,'c'))c.setAttribute('r',col(c.getAttribute('r'))+rowNum);
   const src=plan.rows[i];
   for(let j=0;j<headers.length;j++){
    const address=XLSX.utils.encode_col(j)+rowNum,cell=list(row,'c').find(c=>c.getAttribute('r')===address),f=cell&&list(cell,'f')[0];
    // Preserve the unlabelled BA2 template cell, including style and content.
    if(type==='orders'&&address==='BA2'&&!String(heads[j]??'').trim())continue;
    // SheetJS expands shared formulas to the formula of each original cell.
    // Write them as individual formulas after moving rows; reject arrays and
    // any shared follower for which the expanded expression is unavailable.
    const formulaType=f?.getAttribute('t');
    if(formulaType&&formulaType!=='shared'&&formulaType!=='normal')throw Error(target.name+' 有未支援的陣列或特殊公式');
    const originalFormula=formulaType==='shared'?sheet[XLSX.utils.encode_col(j)+oldNum]?.f:f?.textContent;
    if(f&&!originalFormula)throw Error(target.name+' 無法安全展開共享公式');
    // SheetJS resolves shared followers to the expression for that exact row.
    // Reusing an existing row needs no formula translation.
    let formula=f?(rowNum===oldNum?originalFormula:shift(originalFormula,rowNum-oldNum)):null;
    if(upgradeAwb&&formula)formula=formula.replace(/(?:'Sheet4'|Sheet4)!/gi,'AWB!');
    if(upgradeAwb&&kind==='fc'&&j===3&&keyCol===0&&NBYEngine.key(heads[j])==='AWB'&&!formula)formula=`VLOOKUP(A${rowNum},AWB!A:B,2,0)`;
    // A template may intentionally repeat a source column (e.g. Customer
    // Reference). Fall back to its original header when no distinct column
    // is present in the source file.
    let v=NBYEngine.val(src,headers[j],heads[j]);
    const oldCell=sheet[XLSX.utils.encode_col(j)+oldNum];
    // SAP's Time column is an Excel fraction of a day. It must not pass
    // through date-only normalization, which silently turns every time to midnight.
    const timeColumn=NBYEngine.key(headers[j])==='TIME'&&oldCell?.t==='n'&&oldCell.z&&XLSX.SSF.is_date(oldCell.z);
    if(timeColumn&&v!==''){
      if(typeof v==='number')v=((v%1)+1)%1;
      else {const date=Object.prototype.toString.call(v)==='[object Date]'?v:new Date(v);if(!Number.isNaN(date.getTime()))v=(date.getHours()*3600000+date.getMinutes()*60000+date.getSeconds()*1000+date.getMilliseconds())/86400000;}
    }
    if(v!==''&&oldCell?.t==='n'&&!timeColumn){
      if(oldCell.z&&XLSX.SSF.is_date(oldCell.z)){
        const date=root.NBYCleanDate(v);if(/^\d{4}-\d{2}-\d{2}$/.test(date))v=Date.parse(date+'T00:00:00Z')/86400000+25569;
      }else if(NBYEngine.qty(v)!==null)v=NBYEngine.qty(v);
    }
    // Orders Update FOB is text in the reference workbook. Use the source
    // string directly, without numeric conversion or rounding.
    if(type==='orders'&&NBYEngine.key(headers[j])==='FOB')v=String(NBYEngine.val(src,headers[j]));
    // Preserve the existing textual Manifest date convention when the
    // template demonstrably uses DD-Mmm-YY, without changing source data.
    if(type==='orders'&&NBYEngine.key(headers[j])==='MANIFEST SCAN DATE'&&oldCell?.t==='s'&&/^\d{1,2}-[A-Za-z]{3}-\d{2}$/.test(String(oldCell.v||''))){
      const date=root.NBYCleanDate(v);if(/^\d{4}-\d{2}-\d{2}$/.test(date)){const [y,m,d]=date.split('-');v=`${d}-${['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][Number(m)-1]}-${y.slice(2)}`;}
    }
    // Cache formula results only when source explicitly supplies the output column.
    if(formula&&!Object.keys(src).some(k=>NBYEngine.key(k)===NBYEngine.key(headers[j])))v='';
    setCell(d,row,address,v,formula);
    // The reference stores empty Tags as an explicit empty string.
    if(type==='orders'&&NBYEngine.key(headers[j])==='TAGS'&&v===''&&!formula){
      const empty=list(row,'c').find(c=>c.getAttribute('r')===address);
      empty.setAttribute('t','inlineStr');const is=d.createElementNS(d.documentElement.namespaceURI,'is'),t=d.createElementNS(d.documentElement.namespaceURI,'t');is.appendChild(t);empty.appendChild(is);
    }
   }
   sd.appendChild(row);
  }
  const end=Math.max(headerAt+1,headerAt+1+plan.rows.length),last=XLSX.utils.encode_col(headers.length-1)+end;
  const dim=list(d,'dimension')[0];if(dim)dim.setAttribute('ref','A1:'+last);
  for(const filter of list(d,'autoFilter'))filter.setAttribute('ref','A'+(headerAt+1)+':'+last);
  zip.file(target.path,text(d));matched.add(kind);count++;
 }
 if(type==='status'){
  const target=targets.find(t=>/^summary$/i.test(t.name)),detail=targets.find(t=>/^detail shipment$/i.test(t.name));
  if(!target||!detail)throw Error('需要 Summary 及 Detail shipment 工作表');
  // Update only an existing date column/row; preserve all history and Expect cells.
  const sd=parse(await zip.file(target.path).async('string')),ss=wb.Sheets[target.name],g=XLSX.utils.sheet_to_json(ss,{header:1,raw:false,defval:''});
  const hi=g.findIndex(r=>r.some(v=>NBYEngine.key(v)==='ACTUALLY SHIPMENT'));if(hi<0)throw Error('Summary 欄位未辨識');
  const dc=g[hi].findIndex(v=>NBYEngine.key(v)==='DATE'),ac=g[hi].findIndex(v=>NBYEngine.key(v)==='ACTUALLY SHIPMENT');
  const excelDate=cell=>{if(!cell)return '';if(cell.t==='n'&&cell.z&&XLSX.SSF.is_date(cell.z)){const d=XLSX.SSF.parse_date_code(cell.v,{date1904:!!wb.Workbook?.WBProps?.date1904});return d?String(d.y).padStart(4,'0')+'-'+String(d.m).padStart(2,'0')+'-'+String(d.d).padStart(2,'0'):'';}return root.NBYCleanDate(cell.w||cell.v);};
  const ri=g.findIndex((r,i)=>i>hi&&excelDate(ss[XLSX.utils.encode_cell({r:i,c:dc})])===summary.date);
  if(ri<0)throw Error('Summary 缺少 Manifest 日期：'+summary.date);
  const ec=g[hi].findIndex(v=>NBYEngine.key(v)==='EXPECT SHIPMENT');
  if(ec<0)throw Error('Summary 缺少 Expect Shipment 欄位');
  const ea=XLSX.utils.encode_cell({r:ri,c:ec}), existing=ss[ea];
  if(summary.verifiedPairs!=null){
   if(existing?.f)throw Error('Expect Shipment 為公式，需確認樣板');
   if(existing&&existing.v!==''&&existing.v!=null&&Number(existing.v)!==summary.verifiedPairs)
    throw Error('Expect Shipment 與樣板歷史數值不同，請確認日期規則：'+summary.date);
   const row=list(sd,'row').find(r=>Number(r.getAttribute('r'))===ri+1);
   if(!row)throw Error('Summary 缺少日期列');
   setCell(sd,row,ea,summary.verifiedPairs);
  }
  zip.file(target.path,text(sd));
  const dd=parse(await zip.file(detail.path).async('string')),ds=wb.Sheets[detail.name],dg=XLSX.utils.sheet_to_json(ds,{header:1,raw:false,defval:''});
  const blocks=[];
  for(let i=0;i<dg.length;i++){
   const productColumn=dg[i].findIndex(v=>NBYEngine.key(v)==='PRODUCT NAME');if(productColumn<0)continue;
   const dateColumn=dg[i].findIndex((v,c)=>excelDate(ds[XLSX.utils.encode_cell({r:i,c})])===summary.date);
   if(dateColumn>=0)blocks.push({header:i,productColumn,dateColumn});
  }
  if(blocks.length!==1)throw Error('Detail shipment 日期區塊不唯一或不存在：'+summary.date);
  const block=blocks[0], total=dg.findIndex((row,i)=>i>block.header&&NBYEngine.key(row[block.productColumn])==='TOTAL');
  if(total<0)throw Error('Detail shipment 區塊缺少 TOTAL');
  const canonical=v=>{let n=NBYEngine.key(v).replace(/^(SP|SU|FA|HO)\d{2}[ -]+/,'').replace(/\s+/g,' ').trim();if(n==='JORDAN TATUM 5 JBY')n='TATUM 5 NBY';return n;};
  const body=list(dd,'sheetData')[0];let totalRow=total+1;
  for(const product of summary.products){
   let target=summary.productAliases?.[NBYEngine.key(product.product)]||product.product;
   const candidates=[];for(let i=block.header+1;i<total;i++)if(canonical(dg[i][block.productColumn])===canonical(target))candidates.push(i);
   if(candidates.length>1){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'AMBIGUOUS'});continue;}
   if(candidates.length===1)continue;
   if(!summary.resolveProduct){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'UNMAPPED'});continue;}
   const resolution=await summary.resolveProduct(product.product,dg.slice(block.header+1,total).map(row=>row[block.productColumn]).filter(Boolean));
   if(!resolution){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'UNCONFIRMED'});continue;}
   if(resolution.action==='map'){
    const matched=[];for(let i=block.header+1;i<total;i++)if(NBYEngine.key(dg[i][block.productColumn])===NBYEngine.key(resolution.target))matched.push(i);
    if(matched.length!==1){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'INVALID_OR_AMBIGUOUS_SELECTION'});continue;}
    summary.productAliases[NBYEngine.key(product.product)]=resolution.target;continue;
   }
   if(resolution.action!=='add'){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'UNCONFIRMED'});continue;}
   const totalNode=list(body,'row').find(row=>Number(row.getAttribute('r'))===totalRow);
   if(!totalNode||list(body,'row').some(row=>Number(row.getAttribute('r'))>totalRow)){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'CANNOT_SAFELY_EXPAND_TEMPLATE'});continue;}
   const templateRow=list(body,'row').find(row=>Number(row.getAttribute('r'))===totalRow-1);
   if(!templateRow){summary.pendingMappings?.push({date:summary.date,product:product.product,reason:'MISSING_ROW_FORMAT'});continue;}
   const row=templateRow.cloneNode(true);row.setAttribute('r',totalRow);
   for(const cell of list(row,'c')){const address=col(cell.getAttribute('r'))+totalRow;cell.setAttribute('r',address);setCell(dd,row,address,'');}
   setCell(dd,row,XLSX.utils.encode_cell({r:totalRow-1,c:block.productColumn}),product.product);
   totalNode.setAttribute('r',totalRow+1);
   for(const cell of list(totalNode,'c')){
    cell.setAttribute('r',col(cell.getAttribute('r'))+(totalRow+1));
    for(const f of list(cell,'f'))f.textContent=f.textContent.replace(/(SUM\(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?)(\d+)(\))/gi,(m,p,end,s)=>p+Math.max(Number(end),totalRow)+s);
   }
   body.insertBefore(row,totalNode);totalRow++;
   const dimension=list(dd,'dimension')[0];if(dimension){const ref=dimension.getAttribute('ref');dimension.setAttribute('ref',ref.replace(/(\$?[A-Z]+\$?)\d+$/,(m,c)=>c+totalRow));}
   summary.productAliases[NBYEngine.key(product.product)]=product.product;
  }
  // A complete explicitly confirmed ledger can populate previously empty cells.
  // Existing different values and formulas are protected; never infer handover.
  const handover=summary.confirmedHandover;
  if(handover){
   const issues=summary.handoverIssues||[],records=handover.records||[],day=handover.pickupDate;
   const fail=reason=>issues.push({date:day,reason});
   let good=handover.complete===true&&records.length>0&&records.every(r=>r.confirmed===true&&r.pickupDate===day&&r.workOrder&&r.product&&Number.isFinite(r.pairs)&&r.pairs>=0);
   const ids=records.map(r=>NBYEngine.key(r.workOrder));if(new Set(ids).size!==ids.length)good=false;
   if(!good)fail('INCOMPLETE_OR_DUPLICATE_EVIDENCE');
   const summaryRows=[];for(let i=hi+1;i<g.length;i++)if(excelDate(ss[XLSX.utils.encode_cell({r:i,c:dc})])===day)summaryRows.push(i);
   const actualBlocks=[];for(let i=0;i<dg.length;i++){const pc=dg[i].findIndex(v=>NBYEngine.key(v)==='PRODUCT NAME');if(pc<0)continue;const dateCol=dg[i].findIndex((v,c)=>excelDate(ds[XLSX.utils.encode_cell({r:i,c})])===day);if(dateCol>=0)actualBlocks.push({header:i,productColumn:pc,dateColumn:dateCol});}
   if(good&&(summaryRows.length!==1||actualBlocks.length!==1)){fail('PICKUP_DATE_NOT_FOUND_OR_AMBIGUOUS');good=false;}
   if(good){
    const ab=actualBlocks[0],end=dg.findIndex((r,i)=>i>ab.header&&NBYEngine.key(r[ab.productColumn])==='TOTAL');
    const groups=new Map();for(const r of records){const name=summary.productAliases?.[NBYEngine.key(r.product)]||r.product;const k=canonical(name);groups.set(k,(groups.get(k)||0)+r.pairs);}
    const writes=[];let incomplete=false;if(end<0){fail('MISSING_TOTAL_ROW');good=false;}
    if(good)for(const [name,count] of groups){const candidates=[];for(let i=ab.header+1;i<end;i++)if(canonical(dg[i][ab.productColumn])===name)candidates.push(i);if(candidates.length!==1){issues.push({date:day,product:name,reason:'PRODUCT_NOT_UNIQUELY_MAPPED'});incomplete=true;continue;}const i=candidates[0],address=XLSX.utils.encode_cell({r:i,c:ab.dateColumn}),cell=ds[address],row=list(body,'row').find(x=>Number(x.getAttribute('r'))===i+1);if(!row||cell?.f||(cell&&cell.v!==''&&cell.v!=null&&Number(cell.v)!==count)){issues.push({date:day,product:name,reason:'DETAIL_CELL_CONFLICT'});incomplete=true;continue;}writes.push({row,address,count});}
    const addr=XLSX.utils.encode_cell({r:summaryRows[0],c:ac}),old=ss[addr],sum=records.reduce((a,r)=>a+r.pairs,0),sumRow=list(sd,'row').find(x=>Number(x.getAttribute('r'))===summaryRows[0]+1);
    if(good&&!incomplete&&(!sumRow||old?.f||(old&&old.v!==''&&old.v!=null&&Number(old.v)!==sum))){fail('SUMMARY_CELL_CONFLICT');good=false;}
    if(good){for(const w of writes)setStatusCell(dd,w.row,w.address,w.count);if(incomplete){handover.partialApplied=writes.length>0;}else{setStatusCell(sd,sumRow,addr,sum);zip.file(target.path,text(sd));handover.applied=true;}}

   }
  }
  zip.file(detail.path,text(dd));
  count=2;
 }
 if(!count||type!=='status'&&!matched.has('fc'))throw Error('找不到可用的 Work Order 樣板工作表');
 if(type==='data'&&plans.some(p=>!matched.has(p.kind)))throw Error('Data Shipping 樣板缺少 FC／SAP／MB52／AWB 工作表');
 let calc=list(book,'calcPr')[0];if(!calc){calc=book.createElementNS(book.documentElement.namespaceURI,'calcPr');book.documentElement.appendChild(calc);}calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');zip.file('xl/workbook.xml',text(book));
 // Calculation chains refer to old row addresses. Excel rebuilds them on open.
 if(zip.file('xl/calcChain.xml')){zip.remove('xl/calcChain.xml');for(const r of list(rels,'Relationship'))if(/calcChain$/.test(r.getAttribute('Type')))r.parentNode.removeChild(r);zip.file('xl/_rels/workbook.xml.rels',text(rels));const types=parse(await zip.file('[Content_Types].xml').async('string'));for(const n of list(types,'Override'))if(n.getAttribute('PartName')==='/xl/calcChain.xml')n.parentNode.removeChild(n);zip.file('[Content_Types].xml',text(types));}
 return zip.generateAsync({type:'uint8array'});
}
root.NBYTemplates={fill};
})(typeof window!=='undefined'?window:globalThis);



