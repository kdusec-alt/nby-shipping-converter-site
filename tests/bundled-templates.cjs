const fs=require('fs'),assert=require('node:assert/strict'),{JSDOM}=require('jsdom');
const w=new JSDOM(fs.readFileSync('index.html','utf8'),{runScripts:'outside-only',url:'https://example.test'}).window;
w.indexedDB={open(){const q={};setTimeout(()=>{q.error=Error('not configured');q.onerror?.()},0);return q}};
for(const path of ['vendor/xlsx.full.min.js','engine.js','templates.js'])w.eval(fs.readFileSync(path,'utf8'));
const book=(count)=>{const wb=w.XLSX.utils.book_new();for(let i=0;i<count;i++)w.XLSX.utils.book_append_sheet(wb,w.XLSX.utils.aoa_to_sheet([['Header']]),'Sheet'+i);return w.XLSX.write(wb,{type:'array',bookType:'xlsx'});};
let requests=[];w.fetch=async url=>{requests.push(url);return {ok:true,arrayBuffer:async()=>book(url.includes('data')?5:1)}};
w.eval(fs.readFileSync('app.js','utf8').replace(/\}\)\(\);\s*$/,'window.TEST={state,loadBundledTemplates};})();'));
(async()=>{const status={name:'existing-history.xlsx',bytes:new Uint8Array([1])};w.TEST.state.templates.status=status;await w.TEST.loadBundledTemplates();assert.equal(w.TEST.state.templates.status,status);assert.equal(w.TEST.state.templates.orders.name,'orders.xlsx');assert.equal(w.TEST.state.templates.data.sheets.length,5);assert.ok(!requests.includes('templates/status.xlsx'));w.close();console.log('PASS bundled defaults preserve existing history');})().catch(e=>{console.error(e);process.exitCode=1});
