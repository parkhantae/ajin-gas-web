/* AjinGas V5.0: private opt-in XLSX sync helpers. No credentials, no URL or data embedded. */
(function(root){
  "use strict";
  const MAX_BYTES=8*1024*1024; // Keep base64 REST traffic bounded.
  function isXlsx(buffer){
    if(!(buffer instanceof ArrayBuffer)||buffer.byteLength<30||buffer.byteLength>MAX_BYTES)return false;
    const u8=new Uint8Array(buffer);
    return u8[0]===80&&u8[1]===75&&(u8[2]===3||u8[2]===5||u8[2]===7);
  }
  function encode(buffer){
    if(!isXlsx(buffer))throw Error('클라우드에는 8MB 이하의 정상 XLSX 파일만 연동할 수 있습니다.');
    const bytes=new Uint8Array(buffer);
    let binary='';
    for(let i=0;i<bytes.length;i+=32768){
      binary+=String.fromCharCode(...bytes.subarray(i,i+32768));
    }
    return btoa(binary);
  }
  function decode(base64){
    if(typeof base64!=='string'||base64.length<100||base64.length>11500000||
      !/^[A-Za-z0-9+/]*={0,2}$/.test(base64))throw Error('클라우드 XLSX 자료 형식 오류');
    let raw;
    try{raw=atob(base64)}catch(_){throw Error('클라우드 XLSX 데이터 복구 실패')}
    const bytes=new Uint8Array(raw.length);
    for(let i=0;i<raw.length;i++)bytes[i]=raw.charCodeAt(i);
    if(!isXlsx(bytes.buffer))throw Error('클라우드 XLSX 압축 자료 오류');
    return bytes.buffer;
  }
  async function hash(buffer){
    if(!isXlsx(buffer))throw Error('엑셀 파일 크기 또는 형식 오류');
    if(!root.crypto?.subtle)throw Error('보안 연결(HTTPS)이 아니어서 파일 검증을 할 수 없습니다.');
    const digest=await root.crypto.subtle.digest('SHA-256',buffer);
    return [...new Uint8Array(digest)].map(n=>n.toString(16).padStart(2,'0')).join('');
  }
  function decision(localHash,remoteHash,lastSyncedHash){
    if(!remoteHash)return 'no-cloud';
    if(!localHash)return 'download';
    if(localHash===remoteHash)return 'current';
    if(lastSyncedHash===localHash)return 'download';
    if(lastSyncedHash===remoteHash)return 'upload-pending';
    return 'conflict';
  }
  root.AjinExcelCloud={encode,decode,hash,decision,isXlsx,MAX_BYTES};
})(window);
