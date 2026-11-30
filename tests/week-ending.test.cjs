const { test }=require('node:test');
const assert=require('node:assert/strict');
const { weekEndingSaturday }=require('../engine');
test('week ending follows pickup date and preserves Saturday',()=>{
 for(const [input,expected] of [['2026-11-26','2026-11-28'],['2026-11-28','2026-11-28'],['2026-11-30','2026-12-05'],['2026-12-31','2027-01-02'],['2026-02-30',''],['','']])assert.equal(weekEndingSaturday(input),expected);
});
