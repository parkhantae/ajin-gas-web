const assert=require('node:assert/strict');
const fs=require('node:fs');const vm=require('node:vm');
const {webcrypto}=require('node:crypto');
const scope={window:{crypto:webcrypto},btoa:s=>Buffer.from(s,'binary').toString('base64'),
  atob:s=>Buffer.from(s,'base64').toString('binary'),Uint8Array,ArrayBuffer};
vm.runInNewContext(fs.readFileSync('excel-cloud.js','utf8'),scope);
const x=scope.window.AjinExcelCloud;
async function main(){
 const buf=new Uint8Array(256);buf.set([0x50,0x4b,0x03,0x04]);
 const data=x.encode(buf.buffer),back=x.decode(data);
 assert.equal(x.encode(back),data);
 assert.equal((await x.hash(back)).length,64);
 assert.equal(x.decision(null,'a',null),'download');
 assert.equal(x.decision('a','b','a'),'download');
 assert.equal(x.decision('b','a','a'),'upload-pending');
 assert.equal(x.decision('a','a','a'),'current');
 assert.equal(x.decision('a','b',null),'conflict');
 assert.equal(x.decision('a',null,null),'no-cloud');
 assert.throws(()=>x.encode(new Uint8Array(30).buffer));
 assert.throws(()=>x.decode('bad!'),/형식/);
 console.log('Excel cloud: hash, base64, conflict, download, no overwrite - PASS');
}
main().catch(e=>{console.error(e);process.exitCode=1});
