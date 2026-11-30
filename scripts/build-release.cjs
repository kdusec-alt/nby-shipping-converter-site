const fs=require('node:fs'),path=require('node:path');
const cfg=JSON.parse(fs.readFileSync('release.json','utf8'));
const sha=process.env.GITHUB_SHA;
if(!/^[a-f0-9]{40}$/.test(sha||''))throw Error('GITHUB_SHA is required');
fs.rmSync('_site',{recursive:true,force:true});fs.mkdirSync('_site');
for(const f of ['index.html','styles.css','app.js','engine.js','templates.js','version-panel.js','version-history.json'])fs.copyFileSync(f,path.join('_site',f));
fs.cpSync('vendor','_site/vendor',{recursive:true});
const index='_site/index.html';fs.writeFileSync(index,fs.readFileSync(index,'utf8').replace(/\?v=shipping-[^\"]+/g,'?v='+cfg.buildId+'-'+sha.slice(0,12)));
fs.writeFileSync('_site/build-info.json',JSON.stringify({version:cfg.version,buildId:cfg.buildId,gitCommitSha:sha,deployedAt:new Date().toISOString()},null,2));
