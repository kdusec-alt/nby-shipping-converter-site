const fs=require('node:fs'),{execFileSync}=require('node:child_process');
const current=JSON.parse(fs.readFileSync('version-history.json','utf8'));
if(!Array.isArray(current)||new Set(current.map(x=>x.version)).size!==current.length)throw Error('Version history must contain unique versions');
let previous;
try{previous=JSON.parse(execFileSync('git',['show','HEAD^:version-history.json'],{encoding:'utf8',stdio:['ignore','pipe','ignore']}));}catch(e){previous=[];}
for(const v of previous){const found=current.find(x=>x.version===v.version);if(!found||JSON.stringify(found)!==JSON.stringify(v))throw Error('Existing release history must remain unchanged: '+v.version);}
console.log('Version history preserved');
