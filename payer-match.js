/* AjinGas V4.4: deterministic payer suggestions. Suggestions never post payments. */
(function(root){
  "use strict";
  const norm=s=>String(s||"").replace(/[^a-zA-Z0-9가-힣]/g,"").toLowerCase();
  function target(payer,aliases){
    const original=String(payer||"").trim();
    const mapped=aliases&&typeof aliases[norm(original)]==="string"?aliases[norm(original)].trim():"";
    return {name:mapped||original,source:mapped?"alias":"exact"};
  }
  function suggestBills(payer,bills,aliases,payments){
    const t=target(payer,aliases),n=norm(t.name);
    if(!n||!bills||typeof bills!=="object")return {...t,keys:[]};
    const paid=new Map();
    for(const p of Array.isArray(payments)?payments:[]){
      if(p&&typeof p.key==="string"&&Number.isSafeInteger(Number(p.amount))&&Number(p.amount)>0)
        paid.set(p.key,(paid.get(p.key)||0)+Number(p.amount));
    }
    const keys=Object.entries(bills).filter(([k,b])=>
      b&&typeof b.name==="string"&&norm(b.name)===n&&
      Number.isSafeInteger(Number(b.total))&&Number(b.total)>=0&&
      Number(b.total)>(paid.get(k)||0)
    ).sort((a,b)=>String(b[1].month||"").localeCompare(String(a[1].month||""),"ko"))
     .map(([k])=>k);
    return {...t,keys};
  }
  function suggestRows(payer,rows,aliases){
    const t=target(payer,aliases),n=norm(t.name);
    const indices=[];
    if(n&&Array.isArray(rows)){
      rows.forEach((r,i)=>{if(r&&norm(r.B)===n)indices.push(i)});
    }
    return {...t,indices};
  }
  root.AjinPayerMatch={normalize:norm,suggestBills,suggestRows};
})(window);
