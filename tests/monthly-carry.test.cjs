const assert=require("node:assert/strict");
const fs=require("node:fs");
const vm=require("node:vm");
const {TextEncoder}=require("node:util");
const context={window:{},TextEncoder};
vm.runInNewContext(fs.readFileSync("meter-ledger.js","utf8"),context);
vm.runInNewContext(fs.readFileSync("monthly-carry.js","utf8"),context);
vm.runInNewContext(fs.readFileSync("xlsx-ledger.js","utf8"),context);
const rollover=context.window.AjinMonthlyCarryover;
const rows=[
 {row:"3",B:"가상상회",C:"100",F:"3",I:"100"},
 {row:"4",B:"예시식당",C:"50",F:"2",I:"20"}
];
const billKey="2026-11|가상상회|3";
const bills={
 [billKey]:{name:"가상상회",month:"2026-11",total:100000},
 "2026-11|예시식당|4":{name:"예시식당",month:"2026-11",total:20000}
};
const payments=[
 {key:billKey,date:"12/03 14:15",payer:"홍길동",amount:60000},
 {key:billKey,date:"12/04 09:00",payer:"김철수",amount:15000,voided:true},
 {key:"2026-11|예시식당|4",date:"11/29 10:30",payer:"예시",amount:20000}
];
const before=JSON.stringify({rows,bills,payments});
const args={rows,sourceMonth:"2026-11",unit:1000,bills,payments};
const plan=rollover.build(args);
assert.equal(plan.targetMonth,"2026-12");
assert.equal(plan.items.length,2);
assert.equal(plan.received,80000);
assert.equal(plan.receivables,40000);
assert.equal(plan.items[0].previousReading,100);
assert.equal(plan.items[0].received,60000,"Cancel a 15000 payment before rollover");
assert.equal(plan.items[0].arrears,40000);
assert.equal(plan.items[0].paymentDetails[0].date,"12/03 14:15","Bank date must remain December");
assert.equal(plan.items[0].paymentDetails[0].payer,"홍길동");
assert.equal(plan.items[0].paymentDetails[1].voided,true);
assert.equal(plan.items[1].arrears,0);
assert.equal(JSON.stringify({rows,bills,payments}),before,"Never rewrite past payments or readings");
const newPayment={key:billKey,date:"12/05 08:10",payer:"홍길동",amount:10000};
const after=rollover.build({...args,payments:[...payments,newPayment]});
assert.equal(after.items[0].received,70000);
assert.equal(after.items[0].arrears,30000,"New payments recalculate November remainder");
assert.equal(after.items[0].paymentDetails[2].date,"12/05 08:10");
assert.equal(rollover.nextMonth("2026-12"),"2027-01");
assert.throws(()=>rollover.nextMonth("2026-13"));
const over=rollover.build({...args,payments:[...payments,{key:billKey,date:"12/06 13:00",amount:80000}]});
assert.equal(over.items[0].arrears,0,"Overpayment cannot become negative carry");
assert.ok(over.warnings.some(x=>x.includes("초과입금")));
const draft=rollover.withExcelDeposits(plan,{candidates:[{sourceKey:billKey,ledgerKey:billKey,alreadyReceived:60000,billTotal:100000,amount:15000,date:"2026-12-04"}],warnings:["날짜 누락"]});
assert.equal(draft.received,95000);
assert.equal(draft.receivables,25000);
assert.equal(draft.items[0].paymentDetails.at(-1).excelPending,true);
assert.equal(plan.items[0].received,60000,"Draft must not mutate ledger plan");
assert.equal(draft.excelReviewWarnings.length,1);
assert.equal(rollover.withExcelDeposits(plan,{error:"헤더 없음"}).receivables,40000);
assert.equal(rollover.withExcelDeposits(plan,{candidates:[{sourceKey:billKey,ledgerKey:billKey,alreadyReceived:0,billTotal:100000,amount:15000}]}).received,80000);
assert.equal(context.window.AjinXlsxLedger.exportCarryover(draft)[0],0x50);
const buffer=context.window.AjinXlsxLedger.exportCarryover(after);
assert.equal(buffer[0],0x50);assert.equal(buffer[1],0x4b);
fs.writeFileSync("tests/generated-carry-verification.xlsx",Buffer.from(buffer));
console.log("Passed 18 checks: November receipts, actual bank dates, canceled payments, late December payments, rollover XLSX");
