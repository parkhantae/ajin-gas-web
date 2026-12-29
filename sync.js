/* AjinGas V4.3: owner-scoped, conflict-detecting ledger merge with sync health. No secrets. */
(function(){
"use strict";
function mergeBooks(local,remote,review){
  const ops=window.AjinLedgerOps;
  if(!ops)throw Error("입금 취소 동기화 모듈이 없습니다. 앱을 새로고침하세요.");
  const obj=x=>x&&typeof x==="object"&&!Array.isArray(x);
  if(!obj(local)||!obj(remote)||!obj(local.bills)||!obj(remote.bills)||!Array.isArray(local.payments)||!Array.isArray(remote.payments))throw Error("입금 장부 형식이 다릅니다. 기존 자료는 변경하지 않았습니다.");
  const bills={...remote.bills};
  for(const [k,b] of Object.entries(local.bills)){
    if(!obj(b))throw Error("거래처 청구 정보가 올바르지 않습니다.");
    const prev=bills[k];
    if(!prev){bills[k]=b;continue}
    const profile=invoice=>({name:invoice.name,month:invoice.month,due:invoice.due||""});
    const fields=["name","month"];
    const detailsConflict=fields.some(f=>String(prev[f]??"")!==String(b[f]??""))||(prev.due&&b.due&&prev.due!==b.due);
    const details=detailsConflict?review("billDetails",k,profile(b),profile(prev)):{...profile(b),due:b.due||prev.due||""};
    const revision=window.AjinBillRevisions;
    if(!revision)throw Error("청구금액 변경 검증 모듈 누락: 새로고침하세요.");
    if(!Number.isSafeInteger(b.total)||!Number.isSafeInteger(prev.total))throw Error("유효하지 않은 청구 금액: "+k);
    let winner;
    try{winner=revision.reconcile(b,prev,k);}
    catch(e){
      const total=review("billAmount",k,b.total,prev.total);
      winner={total,amountRevision:{from:total===prev.total?b.total:prev.total,to:total,at:new Date().toISOString()}};
    }
    bills[k]={...prev,...b,...winner,...details};
  }
  const invoiceDueDates={...(obj(remote.invoiceDueDates)?remote.invoiceDueDates:{})};
  for(const [month,entry] of Object.entries(obj(local.invoiceDueDates)?local.invoiceDueDates:{})){
    const prior=invoiceDueDates[month];
    if(!prior||entry.at>prior.at||(entry.at===prior.at&&entry.date>prior.date))invoiceDueDates[month]=entry;
  }
  const payerMap={...(obj(remote.payerMap)?remote.payerMap:{})};
  for(const [k,v] of Object.entries(obj(local.payerMap)?local.payerMap:{})){
    const previous=Object.hasOwn(payerMap,k)?payerMap[k]:undefined;
    const value=previous&&v&&previous!==v?review("payer",k,v,previous):v||previous;
    Object.defineProperty(payerMap,k,{value,writable:true,enumerable:true,configurable:true});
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
      merged[ix]=samePayment(merged[ix],p)?ops.mergePayment(merged[ix],p):review("payment",k,p,merged[ix]);
    }else{identities.set(k,merged.length);merged.push(p)}
  }
  const other=window.AjinOtherReceipts;
  if(!other&&(local.otherPayers||remote.otherPayers||local.otherReceipts||remote.otherReceipts))throw Error("중량판매 입금 동기화 모듈이 없습니다. 새로고침하세요.");
  const hasExclusions=local.smsExclusions||remote.smsExclusions;
  if(hasExclusions&&!other)throw Error("등록 제외 동기화 모듈이 없습니다. 새로고침하세요.");
  const forKind=kind=>(key,local,cloud)=>review(kind,key,local,cloud);
  const smsExclusions=hasExclusions?other.mergeMap(remote.smsExclusions,local.smsExclusions,forKind("exclusion")):null;
  const otherPayers=other?.mergeMap(remote.otherPayers,local.otherPayers,forKind("salesPayer"));
  const otherReceipts=other?.mergeReceipts(remote.otherReceipts,local.otherReceipts,forKind("salesPayment"));
  const payments=merged.filter(p=>{
    if(!p.signature||!Object.prototype.hasOwnProperty.call(otherReceipts||{},p.signature))return true;
    if(review("category",p.signature,p,otherReceipts[p.signature])!==p)return false;
    delete otherReceipts[p.signature];
    return true;
  });
  const meterEdits=local.meterEdits||remote.meterEdits?window.AjinMeterEdits?.merge(remote.meterEdits,local.meterEdits,forKind("meter")):null;
  if((local.meterEdits||remote.meterEdits)&&!meterEdits)throw Error('검침 수정 동기화 모듈을 읽지 못했습니다.');
  const excelWrites=local.excelWrites||remote.excelWrites?window.AjinExcelWrites?.merge(remote.excelWrites,local.excelWrites,forKind("excelWrite")):null;
  if((local.excelWrites||remote.excelWrites)&&!excelWrites)throw Error('원본 반영 요청 모듈이 없습니다.');
  const carry=[remote.excelCarryRequest,local.excelCarryRequest].filter(r=>typeof r?.id==="string")
    .sort((a,b)=>b.id.localeCompare(a.id))[0];
  return {...remote,...local,bills,payments,payerMap,...(Object.keys(invoiceDueDates).length?{invoiceDueDates}:{}),...(smsExclusions?{smsExclusions}:{}),...(carry?{excelCarryRequest:carry}:{}),...(excelWrites?{excelWrites}:{}),...(meterEdits?{meterEdits}:{}),...(otherPayers&&(local.otherPayers||remote.otherPayers)?{otherPayers}:{}),...(otherReceipts&&(local.otherReceipts||remote.otherReceipts)?{otherReceipts}:{})};
}
const stable=x=>JSON.stringify(x,(_,v)=>v&&typeof v==="object"&&!Array.isArray(v)?Object.fromEntries(Object.entries(v).sort(([a],[b])=>a.localeCompare(b))):v);
window.AjinSync={
 attach({request,notice,isLoggedIn,read,apply,onStatus}){
  const report=(phase,details={})=>{try{onStatus?.(phase,details)}catch(_){}};
  let inProgress=null,timer=null,epoch=0,generation=0,enabled=false;
  const choices=new Map();
  let presented=new Map();
  const conflictStatus=(items,message="")=>{
    enabled=false;
    presented=items;
    report("conflict",{conflicts:[...items.values()],message});
    return false;
  };
  function changed(){
    epoch++;
    if(!enabled||!isLoggedIn())return;
    report('pending');
    clearTimeout(timer);timer=setTimeout(()=>sync(true),1700);
  }
  function reset(){
    enabled=false;
    generation++;
    clearTimeout(timer);
    timer=null;
    choices.clear();
    presented.clear();
    report("off");
  }
  function sync(quiet=false){
    if(inProgress)return inProgress;
    inProgress=run(quiet).finally(()=>{inProgress=null;});
    return inProgress;
  }
  async function resolve(answers){
    if(inProgress)await inProgress;
    if(!isLoggedIn()||!presented.size)return false;
    const next=new Map();
    try{
      for(const answer of answers){
        const item=presented.get(answer.id);
        if(!item||item.revision!==answer.revision)throw Error("충돌 내용이 바뀌었습니다. 다시 확인하세요.");
        let value;
        if(answer.source==="local"||answer.source==="cloud")value=item[answer.source];
        else if(answer.source==="custom"&&item.kind==="payer"){
          value=String(answer.value||"").trim();
          if(!value||value.length>100||/[\r\n]/.test(value))throw Error("거래처 이름을 100자 이내로 입력하세요.");
        }else if(answer.source==="custom"&&item.kind==="billAmount"){
          const raw=String(answer.value??"").trim();
          value=Number(raw.replaceAll(",",""));
          if(!/^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(raw)||!Number.isSafeInteger(value)||value<0)
            throw Error("청구금액을 0 이상의 원 단위 숫자로 입력하세요.");
        }else throw Error("적용할 값을 선택하세요.");
        next.set(item.id,{revision:item.revision,value});
      }
      if(next.size!==presented.size)throw Error("각 충돌에 적용할 값을 선택하세요.");
    }catch(e){return conflictStatus(presented,e.message);}
    for(const [id,choice] of next)choices.set(id,choice);
    return sync(false);
  }
  async function run(quiet){
    if(!isLoggedIn()){if(!quiet)notice("먼저 클라우드 로그인을 해주세요.");return false;}
    const currentGeneration=generation;
    const active=()=>currentGeneration===generation&&isLoggedIn();
    report("syncing");
    let succeeded=false,startEpoch=epoch;
    try{
      for(let i=0;i<4;i++){
        const data=await request("/rest/v1/ajin_backup?select=payload,updated_at&limit=1");
        if(!active())return false;
        const record=Array.isArray(data)?data[0]:null;
        const remote=record?.payload||{bills:{},payments:[],payerMap:{}};
        if(record&&!record.payload)throw Error("서버 장부 형식을 읽을 수 없습니다.");
        const unresolved=new Map();
        const local=read(),merged=mergeBooks(local,remote,(kind,key,local,cloud)=>{
          const id=JSON.stringify([kind,key]),revision=stable([local,cloud]);
          const choice=choices.get(id);
          if(choice?.revision===revision)return choice.value;
          unresolved.set(id,{id,kind,key,revision,local,cloud});
          return local;
        });
        if(epoch!==startEpoch){startEpoch=epoch;continue;}
        if(unresolved.size)return conflictStatus(unresolved);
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
        if(!active())return false;
        if(epoch!==startEpoch){startEpoch=epoch;continue;}
        if(stable(local)!==stable(merged)&&!apply(merged))throw Error("기기 저장 실패. 기존 자료를 보존했습니다.");
        succeeded=true;enabled=true;
        choices.clear();
        presented.clear();
        report('ok',{payments:merged.payments.length,bills:Object.keys(merged.bills).length,checkedAt:Date.now()});
        if(!quiet)notice("안전 동기화 완료 · 입금 "+merged.payments.length+"건 / 거래처 청구 "+Object.keys(merged.bills).length+"건\n다른 기기의 입금도 합쳤습니다. 동일 문자 중복은 한 번만 유지합니다.");
        return true;
      }
      throw Error("다른 기기에서 동시에 수정 중입니다. 잠시 후 다시 동기화를 눌러주세요.");
    }catch(e){
      if(!active())return false;
      enabled=false;
      report('error',{message:String(e.message||e)});
      notice("입금 동기화 중단 · "+String(e.message||e));
      return false;
    }finally{
      if(active()&&succeeded&&epoch!==startEpoch)changed();
    }
  }
  return {changed,reset,sync,resolve};
 }
};
})();
