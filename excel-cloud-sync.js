/* AjinGas V5.0: opt-in cloud workbook link.
 * Read-only retrieval on login; upload only after the user first opts in.
 * Never overwrite a different cloud/local workbook without explicit confirmation. */
(function(root){
 "use strict";
 function attach({request,readLocal,applyRemote,identity,isLoggedIn,status,ask,nativeMode=()=>false}){
  const codec=root.AjinExcelCloud;
  if(!codec)throw Error('클라우드 엑셀 확인 모듈을 불러오지 못했습니다.');
  const base='ajin-xlsx-link-v1';
  let busy=false,checkingCopy=false;
  const userKey=()=>base+'|'+identity();
  const readSetting=key=>{try{return localStorage.getItem(userKey()+'|'+key)}catch(_){return null}};
  const writeSetting=(key,value)=>{localStorage.setItem(userKey()+'|'+key,String(value))};
  const known=()=>readSetting('hash');
  const enabled=()=>readSetting('enabled')==='1';
  const ready=()=>isLoggedIn()&&Boolean(identity());
  const briefPath='/rest/v1/ajin_excel_files?select=file_name,sheet_name,sha256,updated_at&limit=1';
  const filePath='/rest/v1/ajin_excel_files?select=file_name,sheet_name,sha256,updated_at,data_base64&limit=1';
  const first=async(path)=>{const rows=await request(path,{cache:'no-store'});if(!Array.isArray(rows))throw Error('엑셀 서버 응답이 올바르지 않습니다.');return rows[0]||null};
  async function localDigest(){
   const local=await readLocal();
   if(!local)return {local:null,hash:null};
   if(!codec.isXlsx(local.data))throw Error('기기에 저장된 파일 크기가 클라우드 한도를 넘거나 파일 형식이 다릅니다.');
   return {local,hash:await codec.hash(local.data)};
  }
  async function fetchRemote(force=false,expectedName=null){
   const record=await first(filePath);
   if(!record?.data_base64)throw Error('클라우드에 보관된 검침 엑셀이 없습니다.');
   if(expectedName&&record.file_name!==expectedName)throw Error('서버 원본 파일명이 변경됐습니다. 확인 후 가져오세요.');
   const bytes=codec.decode(record.data_base64),digest=await codec.hash(bytes);
   if(digest!==record.sha256)throw Error('클라우드 파일 무결성 검증에 실패했습니다.');
   const {local,hash}=await localDigest();
   if(local&&hash!==digest&&!force&&!ask('이 기기 엑셀과 클라우드 파일이 다릅니다.\n클라우드 파일로 이 기기의 보관본을 교체하시겠습니까?\n입금 장부는 유지됩니다.'))return false;
   const result=await applyRemote(bytes,record.file_name,record.sheet_name||'');
   if(!result)throw Error('클라우드 엑셀은 있으나 검침 시트를 열지 못했습니다. 로컬 파일은 보존했습니다.');
   writeSetting('hash',digest);
   writeSetting('enabled','1');
   showCopy(record,'앱 서버 사본 불러오기 완료');
   return true;
  }
  const formatTime=d=>d.toLocaleString('ko-KR',{timeZone:'Asia/Seoul'});
  function showCopy(record,message='앱 서버 사본'){
   const updatedAt=new Date(record.updated_at);
   const updated=record.updated_at&&!Number.isNaN(updatedAt.getTime())?formatTime(updatedAt):'확인할 수 없음';
   status(message+' · '+record.file_name+(record.sheet_name?' · '+record.sheet_name:'')+
    '\n앱 서버 사본 최종 갱신: '+updated+'\n앱 서버 확인 시각: '+formatTime(new Date()));
  }
  async function checkCopy(){
   if(!ready()||busy||checkingCopy)return false;
   const owner=identity();
   const sameAccount=()=>!busy&&ready()&&identity()===owner;
   checkingCopy=true;
   try{
    const record=await first(briefPath);
    if(!sameAccount())return false;
    if(!record){status('앱 서버에 보관된 엑셀 사본이 없습니다.');return false;}
    showCopy(record);
    return true;
   }catch(e){if(sameAccount())status('앱 서버 사본 확인 실패 · '+String(e.message||e));return false;}
   finally{checkingCopy=false;}
  }
  async function refresh(force=false){
   if(!ready()||busy)return false;
   busy=true;
   try{
    const remote=await first(briefPath);
    if(!remote){status('클라우드에 엑셀이 없습니다. 이 기기에서 엑셀 선택 후 [클라우드에 이 엑셀 연동]을 누르세요.');return false}
    const {local,hash}=await localDigest();
    if(nativeMode()){
      if(local&&local.name!==remote.file_name&&!force){status('다른 원본 파일명 · '+remote.file_name+' · 확인 후 [클라우드 엑셀 가져오기]를 누르세요.');return false;}
      if(hash!==remote.sha256){status('앱이 전송한 최신 엑셀을 불러오는 중…');return await fetchRemote(true,remote.file_name);}
      writeSetting('hash',hash);writeSetting('enabled','1');
      showCopy(remote,'앱 서버 사본과 현재 엑셀 일치');return true;
    }
    const action=codec.decision(hash,remote.sha256,known());
    if(action==='current'){
      if(local.sheetName!==(remote.sheet_name||'')&&known()===hash){
        status('다른 기기에서 변경한 검침 시트를 불러오는 중…');
        await fetchRemote(true);return true;
      }
      writeSetting('hash',hash);
      writeSetting('enabled','1');
      showCopy(remote,'앱 서버 사본과 현재 엑셀 일치');
      return true;
    }
    if(action==='download'){
      status('클라우드에서 검침 엑셀을 불러오는 중…');
      await fetchRemote(true);return true;
    }
    if(force){
      return await fetchRemote(true);
    }
    status(action==='upload-pending'?
      '이 기기의 엑셀이 클라우드보다 새 파일입니다. [이 기기 엑셀 올리기]를 눌러 동기화하세요.':
      '기기 엑셀과 클라우드 엑셀이 다릅니다. 자동 덮어쓰지 않았습니다. 가져오기 또는 올리기를 선택하세요.');
    return false;
   }catch(e){status('엑셀 연동 확인 실패: '+String(e.message||e));return false}
   finally{busy=false}
  }
  async function upload(force=false){
   if(nativeMode())return status('앱 원본 전송 모드 · 웹에서는 업로드하지 않습니다. 최신 파일만 가져옵니다.'),false;
   if(!ready())return status('클라우드 로그인 후 엑셀 연동을 이용할 수 있습니다.'),false;
   if(busy)return false;
   busy=true;
   try{
    const {local,hash}=await localDigest();
    if(!local)throw Error('먼저 검침 엑셀 파일을 선택하세요.');
    const remote=await first(briefPath);
    const serverMatches=remote&&remote.sha256===hash&&remote.sheet_name===(local.sheetName||'');
    if(serverMatches){
      writeSetting('enabled','1');writeSetting('hash',hash);
      showCopy(remote,'앱 서버 사본과 현재 엑셀 일치 · 자동 연동 켜짐');
      return true;
    }
    if(remote&&remote.sha256!==hash){
      if(!force&&remote.sha256!==known()){
        status('다른 기기에서 다른 엑셀이 연동되어 있습니다. 자동 교체를 막았습니다.');
        return false;
      }
      if(force&&!ask('클라우드의 검침 엑셀을 이 기기의 '+local.name+' 파일로 교체하시겠습니까?\n다른 기기에서 같은 파일을 받게 됩니다. 입금 장부는 변경되지 않습니다.'))return false;
    }
    if(!enabled()&&!force){
      status('자동 연동은 수동으로 처음 한 번 켜야 합니다.');return false;
    }
    status('선택한 검침 엑셀을 비공개 클라우드에 저장하는 중…');
    const body=JSON.stringify({file_name:local.name,sheet_name:local.sheetName||'',
      sha256:hash,data_base64:codec.encode(local.data),updated_at:new Date().toISOString()});
    let result;
    if(remote){
      result=await request('/rest/v1/ajin_excel_files?updated_at=eq.'+encodeURIComponent(remote.updated_at),{
        method:'PATCH',headers:{'Content-Type':'application/json','Prefer':'return=representation'},body});
      if(!Array.isArray(result)||result.length!==1)throw Error('다른 기기가 동시에 엑셀을 갱신했습니다. 파일을 덮어쓰지 않았습니다.');
    }else{
      result=await request('/rest/v1/ajin_excel_files',{
        method:'POST',headers:{'Content-Type':'application/json','Prefer':'return=representation'},body});
      if(!Array.isArray(result)||result.length!==1)throw Error('클라우드 파일 저장 확인에 실패했습니다.');
    }
    writeSetting('enabled','1');writeSetting('hash',hash);
    showCopy(result[0],'앱 서버 사본 저장 완료 · 자동 연동 켜짐');
    return true;
   }catch(e){status('엑셀 업로드 실패 · 기존 파일은 유지됩니다: '+String(e.message||e));return false}
   finally{busy=false}
  }
  async function enable(){
   if(nativeMode())return refresh();
   if(!ready())return status('먼저 클라우드 로그인을 해주세요.'),false;
   if(!await readLocal()){status('먼저 검침 엑셀 파일을 한 번 선택하세요.');return false}
   if(!ask('선택한 검침 엑셀을 계정 전용 비공개 클라우드에 저장해 휴대폰·컴퓨터에서 함께 사용하시겠습니까?\n원본 파일을 삭제하거나 입금 장부를 변경하지 않습니다.'))return false;
   const previous=readSetting('enabled');
   try{writeSetting('enabled','1')}catch(e){status('브라우저 설정 저장 실패: '+e.message);return false}
   const success=await upload(true);
   if(!success)writeSetting('enabled',previous==='1'?'1':'0');
   return success;
  }
  async function onLocalChange(){
   if(ready()&&enabled())return upload(false);
   return false;
  }
  function logout(){status('엑셀 클라우드 연결 대기 · 로그인하면 공유된 파일을 확인합니다.')}
  return {refresh,checkCopy,fetchRemote,upload,enable,onLocalChange,logout,enabled};
 }
 root.AjinExcelLink={attach};
})(window);
