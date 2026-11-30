(() => {
'use strict';
const root=document.getElementById('versionPanel'),toggle=document.getElementById('versionToggle');
if(!root||!toggle)return;
let info=null,history=[];
const words={
 zh:{title:'部署版本',commit:'程式 Commit',time:'部署時間',history:'版本更新紀錄',repository:'GitHub Repository',added:'新增',fixed:'修正',limits:'已知限制',unavailable:'版本資訊暫時無法讀取'},
 en:{title:'Deployed version',commit:'Source commit',time:'Deployment time',history:'Version history',repository:'GitHub repository',added:'Added',fixed:'Fixed',limits:'Known limitations',unavailable:'Version information is unavailable'},
 vi:{title:'Phiên bản đã triển khai',commit:'Commit mã nguồn',time:'Thời gian triển khai',history:'Lịch sử phiên bản',repository:'Kho GitHub',added:'Mới',fixed:'Đã sửa',limits:'Giới hạn đã biết',unavailable:'Không đọc được thông tin phiên bản'}
};
function textNode(tag,text){const x=document.createElement(tag);x.textContent=text;return x;}
function render(){
 const lang=document.documentElement.lang.startsWith('vi')?'vi':document.documentElement.lang.startsWith('en')?'en':'zh', t=words[lang];
 toggle.textContent='GitHub · '+(info?.version||t.title);
 root.replaceChildren();
 if(!info){root.append(textNode('p',t.unavailable));return;}
 root.append(textNode('strong',t.title+': '+info.version),textNode('p','Build ID: '+info.buildId),textNode('p',t.commit+': '+info.gitCommitSha),textNode('p',t.time+': '+info.deployedAt));
 const link=textNode('a',t.repository);link.href='https://github.com/kdusec-alt/nby-shipping-converter-site';link.target='_blank';link.rel='noopener noreferrer';root.append(link,textNode('h3',t.history));
 for(const v of history){root.append(textNode('h3',v.version+' · '+v.buildId));for(const k of ['added','fixed','limits']){root.append(textNode('strong',t[k]));const ul=document.createElement('ul');for(const line of (v[k]?.[lang]||[]))ul.append(textNode('li',line));root.append(ul);}}
}
Promise.all([fetch('build-info.json',{cache:'no-store'}).then(r=>{if(!r.ok)throw Error('build');return r.json()}),fetch('version-history.json',{cache:'no-store'}).then(r=>r.ok?r.json():[])]).then(([a,b])=>{info=a;history=b;render()}).catch(render);
new MutationObserver(render).observe(document.documentElement,{attributes:true,attributeFilter:['lang']});
render();
})();