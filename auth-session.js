/* AjinGas V4.2 - persistent cloud session, never save passwords. */
(function(root){
  "use strict";
  const KEY="ajin-cloud-session-v1";
  const validUrl=url=>typeof url==="string"&&/^https:\/\/[a-z0-9-]+\.supabase\.co\/?$/i.test(url);
  const validKey=key=>typeof key==="string"&&key.length>10&&!/service_role|sb_secret_/i.test(key);
  function load(){
    try{
      const obj=JSON.parse(localStorage.getItem(KEY)||"null");
      if(!obj||!validUrl(obj.url)||!validKey(obj.key)||typeof obj.refreshToken!=="string"||!obj.refreshToken)return null;
      return {url:obj.url.replace(/\/$/,""),key:obj.key,accessToken:String(obj.accessToken||""),refreshToken:obj.refreshToken,expiresAt:Number(obj.expiresAt)||0,email:String(obj.email||"")};
    }catch(_){return null}
  }
  function save(session){
    if(!session||!validUrl(session.url)||!validKey(session.key)||!session.refreshToken)return false;
    try{
      const data={url:session.url.replace(/\/$/,""),key:session.key,accessToken:session.accessToken||"",refreshToken:session.refreshToken,expiresAt:Number(session.expiresAt)||0,email:String(session.email||"")};
      localStorage.setItem(KEY,JSON.stringify(data));
      return true;
    }catch(_){return false}
  }
  function clear(){try{localStorage.removeItem(KEY);return true}catch(_){return false}}
  async function renew(url,key,refreshToken,networkFetch){
    if(!validUrl(url)||!validKey(key)||!refreshToken)throw Error("저장된 로그인 정보가 올바르지 않습니다.");
    const network=networkFetch||fetch;
    const res=await network(url.replace(/\/$/,"")+"/auth/v1/token?grant_type=refresh_token",{
      method:"POST",headers:{"apikey":key,"Content-Type":"application/json"},
      body:JSON.stringify({refresh_token:refreshToken})
    });
    let obj={};
    try{obj=await res.json()}catch(_){}
    if(!res.ok||!obj.access_token||!obj.refresh_token){
      const error=new Error(obj.error_description||obj.msg||obj.message||obj.error||"세션 갱신 거부됨");
      error.status=res.status;throw error;
    }
    return {accessToken:obj.access_token,refreshToken:obj.refresh_token,expiresAt:obj.expires_at?Number(obj.expires_at)*1000:Date.now()+Math.max(60,Number(obj.expires_in)||3600)*1000};
  }
  root.AjinCloudSession={load,save,clear,renew};
})(window);
