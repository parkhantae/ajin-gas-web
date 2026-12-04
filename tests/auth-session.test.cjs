const assert = require("node:assert/strict");
const vm = require("node:vm");
const fs = require("node:fs");
const data = new Map();
const sandbox = {
  window: {},
  localStorage: {
    getItem: key => data.get(key) ?? null,
    setItem: (key,value) => data.set(key,String(value)),
    removeItem: key => data.delete(key)
  },
  Date
};
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync("auth-session.js","utf8"),sandbox);
const session = sandbox.window.AjinCloudSession;
const url = "https://test-project.supabase.co";
const key = "sb_publishable_test_public_key_123456";
const seed = {url,key,accessToken:"short-lived-access",refreshToken:"sensitive-refresh-1",email:"admin@example.com",expiresAt:Date.now()+3600000,password:"never-save-password"};
assert.equal(session.save(seed),true);
assert.equal(session.load().refreshToken,seed.refreshToken);
assert.equal(session.load().email,seed.email);
assert.equal(data.values().next().value.includes("never-save-password"),false,"password must never be stored");
assert.equal(session.save({...seed,key:"sb_secret_bad"}),false,"reject secret keys");
assert.equal(session.save({...seed,url:"http://untrusted.example"}),false,"reject unrelated URLs");
assert.equal(session.load().refreshToken,seed.refreshToken,"invalid update must not overwrite session");
async function run(){
 let sent=null;
 const next=await session.renew(url,key,"sensitive-refresh-1",async(address,options)=>{
   sent={address,options};
   return {ok:true,status:200,json:async()=>({access_token:"new-access",refresh_token:"new-refresh",expires_in:3600})};
 });
 assert.equal(next.accessToken,"new-access");
 assert.equal(next.refreshToken,"new-refresh");
 assert.ok(next.expiresAt>Date.now()+3500000);
 assert.match(sent.address,/grant_type=refresh_token$/);
 assert.equal(JSON.parse(sent.options.body).refresh_token,"sensitive-refresh-1");
 assert.equal(sent.options.headers.apikey,key);
 let failed=false;
 try {
   await session.renew(url,key,"sensitive-refresh-1",async()=>({ok:false,status:401,json:async()=>({error:"invalid_grant"})}));
 } catch(e){failed=e.status===401}
 assert.equal(failed,true,"expired session must be rejected");
 assert.equal(session.clear(),true);
 assert.equal(session.load(),null);
 console.log("PASS: login persistence, password exclusion, token rotation, expiry, logout");
}
run().catch(err=>{console.error(err);process.exit(1)});
