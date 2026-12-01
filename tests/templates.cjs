const fs=require('fs'),assert=require('node:assert/strict');const {JSDOM}=require('jsdom');
const w=new JSDOM('',{runScripts:'outside-only'}).window;
w.eval(fs.readFileSync('vendor/xlsx.full.min.js','utf8'));w.eval(fs.readFileSync('engine.js','utf8'));w.eval(fs.readFileSync('templates.js','utf8'));
w.JSZip=require('../vendor/jszip.min.js');const load=w.JSZip.loadAsync;w.JSZip.loadAsync=b=>load(Buffer.from(b));w.NBYCleanDate=String;
(async()=>{
 const wb=w.XLSX.utils.book_new();
 w.XLSX.utils.book_append_sheet(wb,w.XLSX.utils.aoa_to_sheet([['Date','Actually Shipment','Expect Shipment'],['2026-11-19',456,500],['2026-11-20',9,400]]),'Summary');
 w.XLSX.utils.book_append_sheet(wb,w.XLSX.utils.aoa_to_sheet([['Product Name','2026-11-19','2026-11-20'],['Sabrina',456,9],['TOTAL',456,9]]),'Detail shipment');
 for(let i=0;i<5;i++)w.XLSX.utils.book_append_sheet(wb,w.XLSX.utils.aoa_to_sheet([['history',i]]),'History'+i);
 const bytes=w.XLSX.write(wb,{type:'array',bookType:'xlsx'}),pending=[];
 const out=await w.NBYTemplates.fill(bytes,[],'status',{date:'2026-11-20',products:[{product:'Sabrina'},{product:'Unknown'}],productAliases:{},resolveProduct:async()=>null,pendingMappings:pending});
 const result=w.XLSX.read(out,{type:'array'});assert.equal(result.SheetNames.length,7);assert.equal(result.Sheets.Summary.B3.v,9);assert.equal(result.Sheets.Summary.B2.v,456);assert.equal(result.Sheets.Summary.C3.v,400);assert.equal(result.Sheets['Detail shipment'].C2.v,9);assert.equal(pending[0].reason,'UNCONFIRMED');
 const again=await w.NBYTemplates.fill(out,[],'status',{date:'2026-11-20',products:[{product:'Unknown'}],productAliases:{},resolveProduct:async()=>null,pendingMappings:[]});const rerun=w.XLSX.read(again,{type:'array'});assert.equal(rerun.Sheets.Summary.B3.v,9);assert.equal(rerun.Sheets['Detail shipment'].C2.v,9);
 const fresh=w.XLSX.utils.book_new();w.XLSX.utils.book_append_sheet(fresh,w.XLSX.utils.aoa_to_sheet([['Date','Actually Shipment','Expect Shipment'],['2026-11-19',7,5],['2026-11-20','',3]]),'Summary');w.XLSX.utils.book_append_sheet(fresh,w.XLSX.utils.aoa_to_sheet([['Product Name','2020-01-01'],['Sabrina',7],['TOTAL',7],[],['Product Name','2026-11-20'],['FA26 Sabrina',''],['TOTAL',0]]),'Detail shipment');for(let i=0;i<5;i++)w.XLSX.utils.book_append_sheet(fresh,w.XLSX.utils.aoa_to_sheet([['history',i]]),'History'+i);
 fresh.Sheets['Detail shipment'].B7={t:'n',v:0,f:'SUM(B6:B6)'};
 const source=w.XLSX.write(fresh,{type:'array',bookType:'xlsx'}),ledger={complete:true,pickupDate:'2026-11-20',records:[{confirmed:true,pickupDate:'2026-11-20',workOrder:'A',product:'Sabrina',pairs:2}]},issues=[];
 const filled=await w.NBYTemplates.fill(source,[],'status',{date:'2026-11-20',products:[],productAliases:{},pendingMappings:[],confirmedHandover:ledger,handoverIssues:issues});const result2=w.XLSX.read(filled,{type:'array'});assert.equal(ledger.applied,true);assert.equal(issues.length,0);assert.equal(result2.Sheets.Summary.B3.v,2);assert.equal(result2.Sheets['Detail shipment'].B6.v,2);assert.equal(result2.Sheets['Detail shipment'].B2.v,7);assert.equal(result2.SheetNames.length,7);
 assert.equal(result2.Sheets['Detail shipment'].B7.f,'SUM(B6:B6)');const filled2=await w.NBYTemplates.fill(filled,[],'status',{date:'2026-11-20',products:[],productAliases:{},pendingMappings:[],confirmedHandover:ledger,handoverIssues:[]});assert.equal(w.XLSX.read(filled2,{type:'array'}).Sheets.Summary.B3.v,2);
 const conflicts=[],different={...ledger,records:[{...ledger.records[0],pairs:3}],applied:false};const protectedOutput=await w.NBYTemplates.fill(filled,[],'status',{date:'2026-11-20',products:[],productAliases:{},pendingMappings:[],confirmedHandover:different,handoverIssues:conflicts});assert.equal(w.XLSX.read(protectedOutput,{type:'array'}).Sheets.Summary.B3.v,2);assert.ok(conflicts.length);

 const partial={complete:true,pickupDate:'2026-11-20',records:[{confirmed:true,pickupDate:'2026-11-20',workOrder:'A',product:'Sabrina',pairs:2},{confirmed:true,pickupDate:'2026-11-20',workOrder:'B',product:'Unknown',pairs:3}]},partialIssues=[];
 const partialOut=await w.NBYTemplates.fill(source,[],'status',{date:'2026-11-20',products:[],productAliases:{},pendingMappings:[],confirmedHandover:partial,handoverIssues:partialIssues});const pw=w.XLSX.read(partialOut,{type:'array'});assert.equal(pw.Sheets['Detail shipment'].B6.v,2);assert.ok(!pw.Sheets.Summary.B3||pw.Sheets.Summary.B3.v==='');assert.equal(partial.partialApplied,true);assert.equal(!!partial.applied,false);assert.ok(partialIssues.some(x=>x.reason==='PRODUCT_NOT_UNIQUELY_MAPPED'));assert.equal(pw.Sheets['Detail shipment'].B2.v,7);assert.equal(pw.Sheets['Detail shipment'].B7.f,'SUM(B6:B6)');
 const partialAgain=await w.NBYTemplates.fill(partialOut,[],'status',{date:'2026-11-20',products:[],productAliases:{},pendingMappings:[],confirmedHandover:partial,handoverIssues:[]});assert.equal(w.XLSX.read(partialAgain,{type:'array'}).Sheets['Detail shipment'].B6.v,2);

 console.log('PASS: unknown product remains pending without blocking; actual and history remain unchanged on rerun.');w.close();
})().catch(e=>{console.error(e);process.exit(1)});
