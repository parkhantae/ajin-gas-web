/* OneDrive personal: delegated Graph access via authorization code + PKCE. */
(function(root){
"use strict";
const clientId="642c324a-a18f-4bc7-ac0d-2ce2170c89c1";
const authority="https://login.microsoftonline.com/consumers/oauth2/v2.0";
const graph="https://graph.microsoft.com/v1.0";
const redirect=new URL("index.html",location.href).href;
const storageKey="ajin-onedrive-v1";
const scopes="https://graph.microsoft.com/Files.ReadWrite offline_access";
const encoder=new TextEncoder();
const base64url=bytes=>btoa(String.fromCharCode(...bytes)).replace(/=/g,"").replace(/\+/g,"-").replace(/\//g,"_");
const state=()=>JSON.parse(sessionStorage.getItem(storageKey)||"{}");
const setState=value=>sessionStorage.setItem(storageKey,JSON.stringify(value));
const linkKey=storageKey+"-link";
const status=text=>{const el=document.getElementById("onedrive-carry-status");if(el)el.textContent=text;};
let access=null, pendingToken=null;
function shareId(link){
 const url=new URL(link);
 if(url.protocol!=="https:"||url.username||url.password||!["1drv.ms","onedrive.live.com"].includes(url.hostname))
  throw Error("OneDrive 원본의 공유 링크를 입력하세요.");
 return "u!"+base64url(encoder.encode(url.href));
}
async function connect(link){
 const id=link?shareId(link):localStorage.getItem(linkKey);
 if(!id)throw Error("OneDrive 운영 원본의 공유 링크를 먼저 연결하세요.");
 const saved=localStorage.getItem(linkKey)||"";
 if(saved!==id){localStorage.setItem(linkKey,id);sessionStorage.removeItem(storageKey);access=null;}
 if(access?.until>Date.now()+60000||state().refresh)return;
 const verifier=base64url(crypto.getRandomValues(new Uint8Array(48)));
 const nonce=base64url(crypto.getRandomValues(new Uint8Array(24)));
 const challenge=base64url(new Uint8Array(await crypto.subtle.digest("SHA-256",encoder.encode(verifier))));
 setState({verifier,nonce});
 const url=new URL(authority+"/authorize");
 url.search=new URLSearchParams({client_id:clientId,response_type:"code",response_mode:"query",
   redirect_uri:redirect,scope:scopes,code_challenge:challenge,code_challenge_method:"S256",state:nonce});
 location.assign(url);
}
async function exchange(parameters){
 const response=await fetch(authority+"/token",{method:"POST",body:new URLSearchParams({
  client_id:clientId,scope:scopes,...parameters
 })});
 const data=await response.json();
 if(!response.ok||!data.access_token)throw Error("Microsoft 로그인 실패 ("+(data.error||response.status)+"). 앱 등록과 권한을 확인하세요.");
 access={value:data.access_token,until:Date.now()+Number(data.expires_in||3600)*1000};
 setState({refresh:data.refresh_token||state().refresh||""});
 return access.value;
}
async function finish(){
 const url=new URL(location.href), saved=state();
 const code=url.searchParams.get("code"),error=url.searchParams.get("error");
 if(!code&&!error)return;
 const nonce=url.searchParams.get("state");
 for(const key of ["code","state","error","error_description","error_uri","session_state"])url.searchParams.delete(key);
 history.replaceState(history.state,"",url);
 if(!saved.nonce||saved.nonce!==nonce||!saved.verifier)throw Error("Microsoft 로그인 요청이 만료되었습니다. 원본 연결을 다시 누르세요.");
 if(error){setState({});throw Error("Microsoft 로그인 또는 쓰기 권한 승인이 완료되지 않았습니다 ("+error+").");}
 setState({});
 await exchange({grant_type:"authorization_code",code,redirect_uri:redirect,code_verifier:saved.verifier});
 status("OneDrive 로그인 완료 · 다음 달 원본 저장 버튼을 누르세요.");
}
async function token(){
 await ready;
 if(access?.until>Date.now()+60000)return access.value;
 if(!state().refresh)throw Error("OneDrive 원본 연결 버튼으로 Microsoft 로그인부터 완료하세요.");
 if(!pendingToken)pendingToken=exchange({grant_type:"refresh_token",refresh_token:state().refresh})
  .catch(e=>{setState({});throw e}).finally(()=>pendingToken=null);
 return pendingToken;
}
function fileChanged(){
 return Object.assign(Error("OneDrive 원본이 변경되었습니다."),{retryable:true});
}
async function responseError(response,stage){
 if(response.status===412)return fileChanged();
 const body=await response.json().catch(()=>null);
 const code=body?.error?.code;
 if(response.status===423||["resourceLocked","locked","lockMismatch"].includes(code))
  return Object.assign(Error("OneDrive 원본이 편집 중입니다. Excel에서 파일을 저장하고 닫아 주세요."),{retryable:true,locked:true});
 if(response.status===409&&["conflict","resourceModified","uploadSessionConflict"].includes(code))
  return fileChanged();
 const detail=typeof code==="string"&&/^[a-zA-Z0-9_]{1,64}$/.test(code)?" · "+code:"";
 return Error(stage+" 실패 (HTTP "+response.status+detail+").");
}
async function request(path, options={}){
 const response=await fetch(graph+path,{cache:"no-store",...options,headers:{Authorization:"Bearer "+await token(),...options.headers}});
 if(!response.ok)throw await responseError(response,"OneDrive 연결 또는 원본 쓰기");
 return response.json();
}
function filePath(item){
 const drive=item.parentReference?.driveId;
 if(!drive||!item.id)throw Error("OneDrive 원본 파일의 위치를 확인할 수 없습니다.");
 return "/drives/"+encodeURIComponent(drive)+"/items/"+encodeURIComponent(item.id);
}
async function open(previousTag=''){
 const id=localStorage.getItem(linkKey);
 if(!id)throw Error("OneDrive 원본 공유 링크를 먼저 연결하세요.");
 const item=await request("/shares/"+encodeURIComponent(id)+"/driveItem",{headers:{Prefer:"redeemSharingLinkIfNecessary"}});
 const path=filePath(item);
 const current=await request(path);
 if(!current.file||!current.eTag||current.name!=="체적검침(b).xlsx")
  throw Error("연결된 파일: "+(current.name||"이름을 확인할 수 없음")+" · [OneDrive 운영 원본 연결]에서 체적검침(b).xlsx 링크를 선택하세요.");
 if(previousTag&&current.eTag===previousTag)return {item:current,path,bytes:null};
 const url=new URL(current["@microsoft.graph.downloadUrl"]);
 if(url.protocol!=="https:")throw Error("OneDrive 다운로드 주소가 올바르지 않습니다.");
 const response=await fetch(url,{cache:"no-store"});
 if(!response.ok)throw Error("OneDrive 원본 다운로드 실패 (HTTP "+response.status+").");
 const bytes=await response.arrayBuffer();
 if(bytes.byteLength!==current.size)throw fileChanged();
 return {item:current,path,bytes};
}
async function save(snapshot,bytes,stillValid=()=>true){
 if(!stillValid())throw fileChanged();
 const current=await request(snapshot.path);
 if(current.eTag!==snapshot.item.eTag)throw fileChanged();
 const session=await request(snapshot.path+"/createUploadSession",{method:"POST",headers:{
  "If-Match":snapshot.item.eTag,"Content-Type":"application/json"
 },body:JSON.stringify({item:{"@microsoft.graph.conflictBehavior":"replace"}})});
 const url=new URL(session.uploadUrl);
 if(url.protocol!=="https:")throw Error("OneDrive 업로드 주소가 올바르지 않습니다.");
 let response;
 try{
  const latest=await request(snapshot.path);
  if(latest.eTag!==snapshot.item.eTag||!stillValid())throw fileChanged();
  response=await fetch(url,{method:"PUT",headers:{"Content-Range":"bytes 0-"+(bytes.length-1)+"/"+bytes.length},
   body:bytes});
  if(![200,201].includes(response.status))throw await responseError(response,"OneDrive 원본 저장");
 }catch(e){
  await fetch(url,{method:"DELETE",signal:AbortSignal.timeout(5000)}).catch(()=>{});
  throw e;
 }
 const saved=await response.json();
 if(saved.id!==snapshot.item.id||saved.size!==bytes.length||saved.eTag===snapshot.item.eTag)
  throw Error("OneDrive 저장 결과를 확인하지 못했습니다. 먼저 원본 탭을 확인하세요.");
 const verified=await open();
 if(verified.item.id!==saved.id)throw Error("저장된 OneDrive 파일을 다시 확인할 수 없습니다.");
 const digest=async data=>base64url(new Uint8Array(await crypto.subtle.digest("SHA-256",data)));
 if(await digest(verified.bytes)!==await digest(bytes))
  throw Error("OneDrive 파일이 저장 직후 변경됐습니다. 먼저 원본 탭을 확인하세요.");
 return true;
}
const ready=finish().catch(e=>status(e.message));
document.getElementById("onedrive-carry-connect")?.addEventListener("click",async()=>{
 try{
  const entered=prompt("OneDrive의 체적검침(b).xlsx 운영 원본 공유 링크를 입력하세요. 이월 엑셀이나 복사본의 링크는 사용할 수 없습니다.");
  if(!entered)return;
  await connect(entered.trim());
  if(access||state().refresh){await open();status("OneDrive 원본 연결 완료");}
 }catch(e){status(e.message);}
});
root.AjinOneDriveCarry={open,save,connect,linkId:()=>localStorage.getItem(linkKey),isLinked:()=>Boolean(localStorage.getItem(linkKey)),
 hasSession:async()=>{await ready;return Boolean(access?.until>Date.now()+60000||state().refresh);}
};
})(window);
