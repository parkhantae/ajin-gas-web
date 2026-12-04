/* AjinGas V5.1: review changes to previously registered invoice amounts. */
(function(root){
"use strict";
function pending(rows,month,unit,bills){
  if(!Array.isArray(rows)||!bills||typeof bills!=="object"||!/^\d{4}-\d{2}$/.test(month))return [];
  const result=[];
  for(const row of rows){
    if(!row||!row.B||!row.row)continue;
    const key=month+"|"+row.B+"|"+row.row;
    const old=bills[key];
    if(!old)continue;
    const amount=Number(row.I)*Number(unit);
    if(row.I==null||row.I===""||!Number.isSafeInteger(amount)||amount<0)continue;
    if(!Number.isSafeInteger(old.total)||old.total<0)continue;
    if(amount!==old.total)result.push({key,name:old.name,month,previousTotal:old.total,newTotal:amount});
  }
  return result;
}
function apply(bills,changes,now){
  if(!Array.isArray(changes))throw Error("청구금액 변경 대상 오류");
  const at=now||new Date().toISOString();
  if(!Number.isFinite(Date.parse(at)))throw Error("변경 시각 오류");
  const next={...bills};
  for(const change of changes){
    const prior=next[change.key];
    if(!prior||prior.total!==change.previousTotal||!Number.isSafeInteger(change.newTotal)||change.newTotal<0)
      throw Error("청구서 금액이 변경되었습니다. 다시 확인하세요: "+change.key);
    next[change.key]={...prior,total:change.newTotal,
      amountRevision:{from:change.previousTotal,to:change.newTotal,at}};
  }
  return next;
}
function reconcile(local,remote,key){
  if(!Number.isSafeInteger(local.total)||!Number.isSafeInteger(remote.total))throw Error("유효하지 않은 청구 금액: "+key);
  const l=local.amountRevision,r=remote.amountRevision;
  const fromLocal=l&&l.from===remote.total&&l.to===local.total;
  const fromRemote=r&&r.from===local.total&&r.to===remote.total;
  if(local.total!==remote.total){
    if(fromLocal&&!fromRemote)return local;
    if(fromRemote&&!fromLocal)return remote;
    throw Error("거래처 청구금액 변경 충돌: "+key);
  }
  if(!l)return r?remote:local;
  if(!r)return local;
  return Date.parse(l.at||"")>=Date.parse(r.at||"")?local:remote;
}
root.AjinBillRevisions={pending,apply,reconcile};
})(window);
