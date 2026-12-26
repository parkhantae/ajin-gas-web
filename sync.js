/* AjinGas V4.3: owner-scoped, conflict-detecting ledger merge with sync health. No secrets. */
(function(){
"use strict";
function mergeBooks(local,remote){
  const ops=window.AjinLedgerOps;
  if(!ops)throw Error("입금 취소 동기화 모듈이 없습니다. 앱을 새로고침하세요.");
  const obj=x=>x&&typeof x==="object"&&!Array.isArray(x);
  if(!obj(local)||!obj(remote)||!obj(local.bills)||!obj(remote.bills)||!Array.isArray(local.payments)||!Array.isArray(remote.payments))throw Error("입금 장부 형식이 다릅니다. 기존 자료는 변경하지 않았습니다.");
  const bills={...remote.bills};
  for(const [k,b] of Object.entries(local.bills)){
    if(!obj(b))throw Error("거래처 청구 정보가 올바르지 않습니다.");
    const prev=bills[k];
    if(!prev){bills[k]=b;continue}
    const fields=["name","month"];
    if(fields.some(f=>String(prev[f]??"")!==String(b[f]??""))||(prev.due&&b.due&&prev.due!==b.due))
      throw Error("거래처명/청구월/기한 충돌: "+k);
    // An explicit Excel amount review can advance a stale device, while
    // unrelated concurrent modifications still halt sync without overwriting.
    const revision=window.AjinBillRevisions;
    if(!revision)throw Error("청구금액 변경 검증 모듈 누락: 새로고침하세요.");
    const winner=revision.reconcile(b,prev,k);
    bills[k]={...prev,...b,...winner,due:b.due||prev.due||""};
  }
  const invoiceDueDates={...(obj(remote.invoiceDueDates)?remote.invoiceDueDates:{})};
  for(const [month,entry] of Object.entries(obj(local.invoiceDueDates)?local.invoiceDueDates:{})){
    const prior=invoiceDueDates[month];
    if(!prior||entry.at>prior.at||(entry.at===prior.at&&entry.date>prior.date))invoiceDueDates[month]=entry;
  }
  const payerMap={...(obj(remote.payerMap)?remote.payerMap:{})};
  for(const [k,v] of Object.entries(obj(local.payerMap)?local.payerMap:{})){
    if(payerMap[k]&&v&&payerMap[k]!==v)throw Error("입금자-거래처 연결 충돌: "+k);
    payerMap[k]=v||payerMap[k];
  }
  const merged=[], identities=new Map(), remoteManual=new Map(), localManual=new Map(),remoteLegacyIndices=new Map();
  function paymentKey(p){
    if(!p||typeof p.key!=="string"||!Number.isSafeInteger(Number(p.amount))||Number(p.amount)<=0||!p.date)throw Error("입금 내역에 올바르지 않은 값이 있습니다.");
    if(p.signature)return "s:"+p.signature;
    if(p.id)return "i:"+p.id;
    return "legacy:"+JSON.stringify([p.key,Number(p.amount),String(p.date)]);
  }
  function samePayment(a,b){return a.key===b.key&&Number(a.amount)===Number(b.amount)}
  for(const p of remote.payments){
    const k=paymentKey(p);
    if(k.startsWith("legacy:")){
      remoteManual.set(k,(remoteManual.get(k)||0)+1);
      const indices=remoteLegacyIndices.get(k)||[];
      indices.push(merged.length);remoteLegacyIndices.set(k,indices);
      merged.push(p);
    }else if(identities.has(k)){
      const index=identities.get(k);
      if(!samePayment(merged[index],p))throw Error("중복 입금 확인값에 다른 내역이 있습니다.");
      merged[index]=ops.mergePayment(merged[index],p);
    }else{identities.set(k,merged.length);merged.push(p)}
  }
  for(const p of local.payments){
    const k=paymentKey(p);
    if(k.startsWith("legacy:")){
      const n=(localManual.get(k)||0)+1;localManual.set(k,n);
      if(n>(remoteManual.get(k)||0))merged.push(p);
      else{
        const ix=(remoteLegacyIndices.get(k)||[])[n-1];
        if(ix===undefined)throw Error("기존 입금 기록 비교에 실패했습니다.");
        merged[ix]=ops.mergePayment(merged[ix],p);
      }
    }else if(identities.has(k)){
      const ix=identities.get(k);
      if(!samePayment(merged[ix],p))throw Error("같은 입금 문자에 다른 거래처/금액이 지정되어 있습니다.");
      merged[ix]=ops.mergePayment(merged[ix],p);
    }else{identities.set(k,merged.length);merged.push(p)}
  }
  const other=window.AjinOtherReceipts;
  if(!other&&(local.otherPayers||remote.otherPayers||local.otherReceipts||remote.otherReceipts))throw Error("중량판매 입금 동기화 모듈이 없습니다. 새로고침하세요.");
  const hasExclusions=local.smsExclusions||remote.smsExclusions;
  if(hasExclusions&&!other)throw Error("등록 제외 동기화 모듈이 없습니다. 새로고침하세요.");
  const smsExclusions=hasExclusions?other.mergeMap(remote.smsExclusions,local.smsExclusions):null;
  const otherPayers=other?.mergeMap(remote.otherPayers,local.otherPayers);
  const otherReceipts=other?.mergeReceipts(remote.otherReceipts,local.otherReceipts);
  if(otherReceipts&&merged.some(p=>p.signature&&Object.prototype.hasOwnProperty.call(otherReceipts,p.signature)))throw Error("같은 입금 문자가 검침 장부와 중량판매 장부에 동시에 등록되어 있습니다. 확인하세요.");
  const meterEdits=local.meterEdits||remote.meterEdits?window.AjinMeterEdits?.merge(remote.meterEdits,local.meterEdits):null;
  if((local.meterEdits||remote.meterEdits)&&!meterEdits)throw Error('검침 수정 동기화 모듈을 읽지 못했습니다.');
  const excelWrites=local.excelWrites||remote.excelWrites?window.AjinExcelWrites?.merge(remote.excelWrites,local.excelWrites):null;
  if((local.excelWrites||remote.excelWrites)&&!excelWrites)throw Error('원본 반영 요청 모듈이 없습니다.');
  const carry=[remote.excelCarryRequest,local.excelCarryRequest].filter(r=>typeof r?.id==="string")
    .sort((a,b)=>b.id.localeCompare(a.id))[0];
  return {...remote,...local,bills,payments:merged,payerMap,...(Object.keys(invoiceDueDates).length?{invoiceDueDates}:{}),...(smsExclusions?{smsExclusions}:{}),...(carry?{excelCarryRequest:carry}:{}),...(excelWrites?{excelWrites}:{}),...(meterEdits?{meterEdits}:{}),...(otherPayers&&(local.otherPayers||remote.otherPayers)?{otherPayers}:{}),...(otherReceipts&&(local.otherReceipts||remote.otherReceipts)?{otherReceipts}:{})};
}
const stable=x=>JSON.stringify(x,(_,v)=>v&&typeof v==="object"&&!Array.isArray(v)?Object.fromEntries(Object.entries(v).sort(([a],[b])=>a.localeCompare(b))):v);
window.AjinSync={
 attach({request,notice,isLoggedIn,read,apply,onStatus}){
  const report=(phase,details={})=>{try{onStatus?.(phase,details)}catch(_){}};
  let running=false,timer=null,epoch=0,enabled=false;
  function changed(){
    epoch++;
    if(!enabled||!isLoggedIn())return;
    report('pending');
    clearTimeout(timer);timer=setTimeout(()=>sync(true),1700);
  }
  function reset(){enabled=false;clearTimeout(timer);timer=null;report('off')}
  async function sync(quiet=false){
    if(!isLoggedIn()){if(!quiet)notice("먼저 클라우드 로그인을 해주세요.");return false}
    if(running)return false;
    running=true;
    report('syncing');
    let succeeded=false,startEpoch=epoch;
    try{
      for(let i=0;i<4;i++){
        const data=await request("/rest/v1/ajin_backup?select=payload,updated_at&limit=1");
        const record=Array.isArray(data)?data[0]:null;
        const remote=record?.payload||{bills:{},payments:[],payerMap:{}};
        if(record&&!record.payload)throw Error("서버 장부 형식을 읽을 수 없습니다.");
        const local=read(),merged=mergeBooks(local,remote);
        if(epoch!==startEpoch){startEpoch=epoch;continue}
        const needsServer=stable(merged)!==stable(remote);
        if(needsServer){
          if(record){
            const path="/rest/v1/ajin_backup?updated_at=eq."+encodeURIComponent(record.updated_at);
            const updated=await request(path,{method:"PATCH",headers:{"Content-Type":"application/json","Prefer":"return=representation"},body:JSON.stringify({payload:merged,updated_at:new Date().toISOString()})});
            if(!Array.isArray(updated)||updated.length!==1)continue;
          }else{
            try{
              await request("/rest/v1/ajin_backup",{method:"POST",headers:{"Content-Type":"application/json","Prefer":"return=representation"},body:JSON.stringify({payload:merged,updated_at:new Date().toISOString()})});
            }catch(e){
              if(/duplicate|conflict|unique|409/i.test(String(e.message||e)))continue;
              throw e;
            }
          }
        }
        if(epoch!==startEpoch){startEpoch=epoch;continue}
        if(stable(local)!==stable(merged)&&!apply(merged))throw Error("기기 저장 실패. 기존 자료를 보존했습니다.");
        succeeded=true;enabled=true;
        report('ok',{payments:merged.payments.length,bills:Object.keys(merged.bills).length,checkedAt:Date.now()});
        if(!quiet)notice("안전 동기화 완료 · 입금 "+merged.payments.length+"건 / 거래처 청구 "+Object.keys(merged.bills).length+"건\n다른 기기의 입금도 합쳤습니다. 동일 문자 중복은 한 번만 유지합니다.");
        return true;
      }
      throw Error("다른 기기에서 동시에 수정 중입니다. 잠시 후 다시 동기화를 눌러주세요.");
    }catch(e){
      enabled=false;
      report('error',{message:String(e.message||e)});
      notice("입금 동기화 중단 · "+String(e.message||e)+"\n기기와 서버의 기존 장부는 자동 교체하지 않았습니다. 입금 자료 백업 후 충돌 내용을 확인하세요.");
      return false;
    }finally{
      running=false;
      if(succeeded&&epoch!==startEpoch)changed();
    }
  }
  return {changed,reset,sync};
 }
};
})();
