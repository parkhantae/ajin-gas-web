/* AjinGas V4.9: reversible payment cancellation, and deterministic cross-device merge.
 * Voided payments remain in the audit trail and duplicate-SMS guard. */
(function(root){
 "use strict";
 const active=p=>!!p&&!p.voided;
 const paymentIdentity=p=>p.signature?"s:"+p.signature:p.id?"i:"+p.id:"legacy:"+JSON.stringify([p.key,Number(p.amount),String(p.date)]);
 function updatedAt(p){
   const t=Date.parse(p?.statusAt||"");
   return Number.isFinite(t)?t:0;
 }
 function mergePayment(remote,local){
   if(!remote||!local||remote.key!==local.key||Number(remote.amount)!==Number(local.amount))
     throw Error("같은 입금 확인값에 서로 다른 금액/거래처가 있습니다.");
   const r=updatedAt(remote),l=updatedAt(local);
   // An equal timestamp conflict conservatively prefers a deletion.
   const chosen=l>r?local:l<r?remote:
      (Boolean(local.voided)&&!Boolean(remote.voided)?local:remote);
   // Leave legacy, untouched receipts unchanged to avoid needless cloud writes.
   if(!r&&!l&&!remote.voided&&!local.voided)return {...remote,...local};
   return {...remote,...local,voided:!!chosen.voided,statusAt:chosen.statusAt||null,
     voidReason:chosen.voided?(chosen.voidReason||"사용자 취소"):null};
 }
 function changeStatus(payment,voided,when,reason){
   if(!payment||!Number.isFinite(Number(payment.amount)))throw Error("입금 내역 오류");
   const ts=when||new Date().toISOString();
   if(!Number.isFinite(Date.parse(ts)))throw Error("기록 시각 오류");
   return {...payment,voided:Boolean(voided),statusAt:ts,voidReason:voided?(reason||"수동 삭제") : null};
 }
 function paid(payments,key){
   return (Array.isArray(payments)?payments:[]).filter(p=>active(p)&&p.key===key)
       .reduce((sum,p)=>sum+Number(p.amount||0),0);
 }
 root.AjinLedgerOps={active,paymentIdentity,mergePayment,changeStatus,paid};
})(window);
