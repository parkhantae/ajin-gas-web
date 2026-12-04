/* AjinGas V4.5: show actual SMS payer separately from billed customer.
 * Does not change balances, payment identities, or existing stored records. */
(function(root){
  "use strict";
  function payerFor(payment){
    if(!payment||typeof payment!=="object")return "";
    const stored=typeof payment.payer==="string"?payment.payer.trim():"";
    if(stored)return stored;
    // Historical SMS signatures: MM/DD HH:mm|account|amount|sender.
    // Never infer the payer from the billed customer name.
    const signature=typeof payment.signature==="string"?payment.signature:"";
    const parts=signature.split("|");
    if(parts.length<4)return "";
    if(!/^\d{2}\/\d{2} \d{2}:\d{2}$/.test(parts[0]))return "";
    if(!/^\d+$/.test(parts[2]))return "";
    if(!Number.isSafeInteger(Number(parts[2]))||Number(parts[2])!==Number(payment.amount))return "";
    return parts.slice(3).join("|").trim().slice(0,120);
  }
  root.AjinPaymentMeta={payerFor};
})(window);
