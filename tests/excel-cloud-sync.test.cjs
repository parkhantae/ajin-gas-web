const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const memory={};
const store={getItem:k=>Object.prototype.hasOwnProperty.call(memory,k)?memory[k]:null,setItem:(k,v)=>{memory[k]=String(v)}};
const bytes=id=>{const a=new Uint8Array(64);a.set([80,75,3,4,id]);return a.buffer};
const codec={
  isXlsx:b=>b instanceof ArrayBuffer&&b.byteLength>30,
  hash:async b=>'hash'+new Uint8Array(b)[4],
  encode:b=>Buffer.from(b).toString('base64'),
  decode:s=>Uint8Array.from(Buffer.from(s,'base64')).buffer,
  decision:(local,remote,last)=>!remote?'no-cloud':!local?'download':local===remote?'current':
    last===local?'download':last===remote?'upload-pending':'conflict'
};
const win={AjinExcelCloud:codec};
vm.runInNewContext(fs.readFileSync('excel-cloud-sync.js','utf8'),{window:win,localStorage:store});
let remote=null,writeCount=0;
async function request(path,init={}){
  if(init.method==='POST'){
    assert.equal(remote,null);const data=JSON.parse(init.body);
    remote={...data,updated_at:'2026-12-04T11:00:00Z'};writeCount++;
    return [remote];
  }
  if(init.method==='PATCH'){
    assert(remote);
    const timestamp=decodeURIComponent(path.split('eq.')[1]);
    if(timestamp!==remote.updated_at)return [];
    remote={...remote,...JSON.parse(init.body),updated_at:'2026-12-04T11:00:0'+String(++writeCount)+'Z'};
    return [remote];
  }
  if(path.includes('data_base64'))return remote?[remote]:[];
  return remote?[{file_name:remote.file_name,sheet_name:remote.sheet_name,sha256:remote.sha256,updated_at:remote.updated_at}]:[];
}
const make=(key,initial=null)=>{
  let local=initial,statuses=[],asks=0;
  const ctl=win.AjinExcelLink.attach({request,readLocal:async()=>local,
    applyRemote:async (buffer,name,sheetName)=>{local={data:buffer,name,sheetName};return true},
    identity:()=>key,isLoggedIn:()=>true,status:s=>statuses.push(s),ask:()=>{asks++;return true}});
  return {ctl,get local(){return local},set local(x){local=x},get asks(){return asks},statuses};
};
async function run(){
  const pc=make('ownerA',{data:bytes(1),name:'12월검침.xlsx',sheetName:'2026년 12월'});
  assert.equal(await pc.ctl.refresh(),false,'No remote file on first launch');
  assert.equal(remote,null,'No silent upload before opt in');
  assert.equal(await pc.ctl.enable(),true);
  assert.equal(remote.file_name,'12월검침.xlsx');
  assert.equal(writeCount,1);
  const mobile=make('ownerB');
  assert.equal(await mobile.ctl.refresh(),true,'Second device must automatically load shared workbook');
  assert.equal(mobile.local.name,'12월검침.xlsx');
  assert.equal(new Uint8Array(mobile.local.data)[4],1);
  assert.equal(await mobile.ctl.refresh(),true,'Repeat refresh is stable');
  assert.equal(writeCount,1,'Read must not rewrite');
  mobile.local={data:bytes(2),name:'1월검침.xlsx',sheetName:'2027년 1월'};
  assert.equal(await mobile.ctl.onLocalChange(),true);
  assert.equal(remote.file_name,'1월검침.xlsx');
  assert.equal(writeCount,2);
  assert.equal(await pc.ctl.refresh(),true,'Other device should receive updated workbook');
  assert.equal(new Uint8Array(pc.local.data)[4],2);
  remote={...remote,file_name:'server-third.xlsx',data_base64:codec.encode(bytes(3)),sha256:'hash3',
    updated_at:'2026-12-04T11:00:08Z'};
  pc.local={data:bytes(4),name:'local-conflict.xlsx',sheetName:'2027년 2월'};
  assert.equal(await pc.ctl.onLocalChange(),false,'Two different edits cannot overwrite each other');
  assert.equal(remote.file_name,'server-third.xlsx');
  assert.equal(await pc.ctl.upload(true),true,'Explicit user overwrite can resolve conflict');
  assert.equal(remote.file_name,'local-conflict.xlsx');
  assert(pc.asks>=2,'Explicit sharing and overwrite approval required');
  console.log('Private XLSX: opt in, new device restore, update, conflict and explicit overwrite - PASS');
}
run().catch(e=>{console.error(e);process.exit(1)});
