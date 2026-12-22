/* AjinGas V4.8: opt-in automatic posting of NEW cloud SMS, only for verified payer links.
 * Never guesses an invoice and never mutates caller data. */
(function(root){
  "use strict";
  const norm=s=>String(s||"").replace(/[^a-zA-Z0-9가-힣]/g,"").toLowerCase();
  const validAmount=v=>Number.isSafeInteger(Number(v))&&Number(v)>0;
  const own=(o,k)=>Object.prototype.hasOwnProperty.call(o,k);
  const payerOf=p=>root.AjinPaymentMeta?.payerFor(p)||(
    typeof p?.payer==="string"?p.payer.trim():""
  );
  function receiptSignature(r){
    return [r.bank_date,r.account_mask,Number(r.amount),r.payer].join("|");
  }
  function resolve(r,book,payments){
    if(!r||!validAmount(r.amount)||!/^([01]\d)\/([0-3]\d) ([0-2]\d):[0-5]\d$/.test(String(r.bank_date||""))||
      !String(r.payer||"").trim()||!String(r.account_mask||"").trim()){
      return {reason:"입금 문자 형식 확인 필요"};
    }
    const sig=receiptSignature(r);
    const other=root.AjinOtherReceipts;
    if(other?.isExcluded(book,sig))return {reason:"등록 제외"};
    if(other&&(other.receipt(book,sig)||(other.alias(book,r.payer)&&other.alias(book,r.payer).type!=="해제")))return {reason:"체적검침 외 별도 입금"};
    if(payments.some(p=>p.signature===sig))return {reason:"중복 입금 문자"};
    const aliases=book.payerMap||{};
    const payerNorm=norm(r.payer);
    if(!payerNorm||!own(aliases,payerNorm)||typeof aliases[payerNorm]!=="string")
      return {reason:"이전에 확인한 입금자 연결 없음"};
    const linkedName=aliases[payerNorm];
    const linkedNorm=norm(linkedName);
    if(!linkedNorm)return {reason:"거래처 연결 없음"};
    // Require a past human-confirmed receipt from this payer to this customer.
    const earlier=payments.filter(p=>!p.autoApplied && !p.voided && norm(payerOf(p))===payerNorm);
    const seenCustomers=new Set(earlier.map(p=>norm(book.bills?.[p.key]?.name)).filter(Boolean));
    if(seenCustomers.size!==1||!seenCustomers.has(linkedNorm))
      return {reason:"기존 수동 확인 기록 부족 또는 동명이인"};
    const matches=Object.entries(book.bills||{}).filter(([key,b])=>{
      if(!b||norm(b.name)!==linkedNorm||!Number.isSafeInteger(Number(b.total))||Number(b.total)<0)return false;
      const paid=payments.filter(p=>p.key===key&&!p.voided).reduce((sum,p)=>sum+Number(p.amount),0);
      return Number.isSafeInteger(paid)&&Number(b.total)>paid;
    });
    if(matches.length!==1)return {reason:matches.length?"미납 청구서가 여러 건":"유효한 미납 청구서 없음"};
    const [key,bill]=matches[0];
    const paid=payments.filter(p=>p.key===key&&!p.voided).reduce((sum,p)=>sum+Number(p.amount),0);
    const balance=Number(bill.total)-paid;
    if(Number(r.amount)>balance)return {reason:"잔액 초과 입금은 직접 확인"};
    return {payment:{
      id:"sms-auto-"+String(r.id),key,amount:Number(r.amount),date:r.bank_date,
      signature:sig,payer:r.payer,autoApplied:true
    },balanceAfter:balance-Number(r.amount)};
  }
  function plan(receipts,book){
    if(!Array.isArray(receipts)||!book||!Array.isArray(book.payments))return {additions:[],skipped:[{reason:"장부 형식 오류"}]};
    const all=book.payments.slice(),additions=[],skipped=[];
    const sorted=receipts.slice().sort((a,b)=>Number(a.id)-Number(b.id));
    for(const r of sorted){
      const res=resolve(r,book,all);
      if(res.payment){all.push(res.payment);additions.push(res.payment)}
      else skipped.push({id:r?.id,reason:res.reason});
    }
    return {additions,skipped};
  }
  root.AjinAutoPay={plan,resolve,receiptSignature};
})(window);
