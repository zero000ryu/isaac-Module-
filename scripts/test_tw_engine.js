// node scripts/test_tw_engine.js
const assert = require('assert'), { TW } = require('../tw-engine.js');
const near = (a, b, e = 1e-6) => assert(Math.abs(a - b) < e, `${a} != ${b}`);
const n = 25, months = Array.from({ length: n }, (_, k) => `${2016 + Math.floor((k + 3) / 12)}-${(k + 3) % 12 + 1}`);
const meta = { months, aprs: ['', '', '', '', ''], bench: Array(n).fill(100) };
const good = (o = {}) => ({ code: '1', name: '好', eps: [1, 2, 3, 4, 5], roe: Array(5).fill(20), div: [1, 2, 3, 4, 5, 6], peA: Array(5).fill(10), peD: Array(6).fill(10), amt: Array(5).fill(1), px: Array.from({ length: n }, (_, k) => 100 + k), ...o });
// 連續成長
assert.equal(TW.streak([1, 2, 3]), 2); assert.equal(TW.streak([3, 2, 3]), 1); assert.equal(TW.streak([0, 1]), 0); assert.equal(TW.streak([null, 1, 2]), 1);
// 滿分公司
near(TW.rate(good({ eps: [1, 2, 3, 4, 5] }), 4, 4).co, 100);
// 不偷看未來：第 i 年之後的資料怎麼改，評分都不變
const a = good(), b = good({ eps: [1, 2, 3, 4, -9], div: [1, 2, 3, 4, 0, 0], peA: [10, 10, 10, 10, 99], roe: [20, 20, 20, 20, 0], peD: [10, 10, 10, 10, 99, 99] });
assert.deepEqual(TW.rate(a, 3, 3), TW.rate(b, 3, 3));
// 虧損年 ROE 以 0 計
assert.equal(TW.rate(good({ eps: [1, 0, 1, 2, 3], roe: [20, null, 20, 20, 20] }), 4, 4).roeMin, 0);
// 一檔股票：20% 部位、80% 現金，扣買進成本
let r = TW.backtest([good()], meta, {});
assert.equal(r.curve.length, n); assert.equal(r.years.length, 2); assert.equal(r.years[0].picks.length, 1);
near(r.curve[12], (1 - .2 * .001425) * (.8 + .2 * 1.12));
// 下市：用最後成交價，不會消失
const dead = good({ px: Array.from({ length: n }, (_, k) => k < 6 ? 100 - 10 * k : null) });
r = TW.backtest([dead], meta, {}); near(r.years[0].picks[0].ret, -50); assert.equal(r.years[1].picks.length, 0);
// 條件：衰退的公司不會入選
assert.equal(TW.backtest([good({ eps: [4, 3, 2, 1, 1] })], meta, {}).years[0].picks.length, 0);
// 單筆與定期定額
let s = TW.invest([100, 110, 121], 0, 1000, false); near(s.fin, 1210 * (1 - .001425) * (1 - .004425)); assert.equal(s.paid, 1000);
s = TW.invest([null, 100, 100, 100], 0, 1000, true); assert.equal(s.paid, 2000); assert(s.ret < 0 && s.ret > -1);
near(TW.stat([1, 2, 1]).mdd, -50);
console.log('ok');
