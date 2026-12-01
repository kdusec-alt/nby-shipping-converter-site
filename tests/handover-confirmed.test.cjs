const {test}=require('node:test');
const assert=require('node:assert/strict');
const {confirmedHandover,weekEndingSaturday}=require('../engine');
const {ordersForHandover}=require('../engine');
test('only explicitly confirmed orders are shipped and duplicate reruns are idempotent',()=>{
 const rows=[{workOrder:'A',product:'Model A',pairs:2},{workOrder:'B',product:'Model B',pairs:1}];
 const events=[{workOrder:'A',confirmed:true,pickupDate:'2026-12-01'},{workOrder:'B',confirmed:false,pickupDate:'2026-12-01'}];
 const first=confirmedHandover(rows,events),second=confirmedHandover(rows,events.concat(events));
 assert.deepEqual(first,second);assert.equal(first.shipped[0].pairs,2);assert.equal(first.pending[0].workOrder,'B');
});
test('conflicting dates are not silently used',()=>assert.throws(()=>confirmedHandover([{workOrder:'A',product:'X',pairs:1}],[{workOrder:'A',confirmed:true,pickupDate:'2026-11-30'},{workOrder:'A',confirmed:true,pickupDate:'2026-12-01'}])));
test('missing SAP verified quantity remains pending',()=>{const x=confirmedHandover([{workOrder:'A',product:'X',pairs:null}],[{workOrder:'A',confirmed:true,pickupDate:'2026-11-30'}]);assert.equal(x.shipped.length,0);assert.equal(x.unmatched.length,1);assert.equal(x.pending.length,1);});
test('weekly report date is based on pickup, including year boundary',()=>{assert.equal(weekEndingSaturday('2026-11-30'),'2026-12-05');assert.equal(weekEndingSaturday('2026-12-31'),'2027-01-02');});
test('orders use explicit pickup scope across dates and never include unconfirmed orders',()=>{const rows=[{'Work Order Nbr':'A','Manifest Scan Date':'2026-11-28'},{'Work Order Nbr':'B','Manifest Scan Date':'2026-11-29'}],events=[{workOrder:'A',confirmed:true,pickupDate:'2026-11-30'}];const r=ordersForHandover(rows,events,'2026-11-30');assert.equal(r.rows.length,1);assert.equal(r.rows[0]['Work Order Nbr'],'A');assert.equal(r.rows[0]['Pick up date'],'2026-11-30');assert.equal(rows[0]['Pick up date'],undefined);assert.equal(ordersForHandover(rows,events,'2026-12-01').rows.length,0);});
test('orders report missing and conflicting FC rows instead of guessing',()=>{const e=[{workOrder:'A',confirmed:true,pickupDate:'2026-11-30'}];assert.equal(ordersForHandover([],e,'2026-11-30').missing.length,1);assert.equal(ordersForHandover([{'Work Order Nbr':'A',v:1},{'Work Order Nbr':'A',v:2}],e,'2026-11-30').ambiguous.length,1);});
