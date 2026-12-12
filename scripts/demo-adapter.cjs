/* Fictional-only, fail-closed adapter. No remote API or workbook access. */
function createRunner(read,ok=()=>{},fail=()=>{}){
  return new Proxy(Object.create(null),{get(_,key){
    if(key==='withSuccessHandler')return fn=>createRunner(read,fn,fail);
    if(key==='withFailureHandler')return fn=>createRunner(read,ok,fn);
    return ()=>Promise.resolve().then(()=>{
      if(key!=='getAppData')throw new Error('Read-only demo. This action requires a private installation.');
      return JSON.parse(JSON.stringify(read()));
    }).then(ok,fail);
  }});
}
if(typeof module!=='undefined'&&module.exports)module.exports={createRunner};
