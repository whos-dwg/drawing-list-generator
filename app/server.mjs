import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { buildPreview, defaultPreset, normalizeScanResult } from './core.mjs';
import { normalizeCadInput } from './cad-input.mjs';
import { canReuseScan } from './scan-cache.mjs';
import { createWorkbookService } from './workbooks.mjs';
import {checkRequest,createJobQueue,maxDwgBytes,pruneFiles,requestError,runPowerShell,servePublic} from './local-service.mjs';

const root=path.dirname(fileURLToPath(import.meta.url)),publicDir=path.join(root,'public'),workerDir=path.join(root,'workers');
const runner=path.join(workerDir,'run-cad-scan.ps1');
const workbooks=createWorkbookService(args=>runPowerShell(path.join(workerDir,'workbook-register.ps1'),args,{timeout:300000}));
const dataDir=process.env.DRAWING_LIST_DATA_DIR || path.join(process.env.LOCALAPPDATA || os.homedir(),'DrawingList');
const cacheDir=path.join(dataDir,'scan-cache'),logDir=path.join(dataDir,'logs','cad-diagnostics');
const settingsFile=path.join(dataDir,'local-settings.json');
const applicationVersion='2026.12.01-v8.20',scannerVersion='drawing-scanner-multiple-frames-8',port=Number(process.env.PORT||4310);
const sessionToken=process.env.DRAWING_LIST_SESSION || crypto.randomBytes(32).toString('hex');
if (!/^[0-9a-f]{64}$/.test(sessionToken)) throw new Error('Invalid launcher session.');
const jobs=createJobQueue(), scanConfigs=new Map();
let active=0, activeScans=0, receiving=0, detected=null, detectedAt=0;
let savedCadInput=normalizeCadInput();
for(const candidate of [settingsFile,path.join(root,'local-settings.json')]){
  try{savedCadInput=normalizeCadInput(JSON.parse(await fs.readFile(candidate,'utf8')).cadInput);break;}
  catch(error){if(error.code!=='ENOENT')console.warn('Unable to read saved CAD settings.');}
}

await fs.mkdir(logDir,{recursive:true});
await pruneLocalData(Date.now()-30*86400000,!process.env.DRAWING_LIST_DATA_DIR);

const server=http.createServer(async(req,res)=>{
  let counted=false;
  try{
    checkRequest(req,server.address().port,sessionToken);
    if(req.method==='GET'&&req.url==='/health') return json(res,200,{ok:true});
    if(!req.url.startsWith('/api/')){
      if(req.method==='GET')return await servePublic(req,res,publicDir);
      throw requestError(404,'Not found.');
    }
    active++;counted=true;
    if(req.method==='GET'&&req.url==='/api/heartbeat')return json(res,200,{ok:true});
    if(req.method==='GET'&&req.url==='/api/preset')return json(res,200,{...defaultPreset,cadInput:savedCadInput});
    if(req.method==='POST'&&req.url==='/api/cad-input'){
      const body=await readJson(req);let config;
      try{config=normalizeCadInput(body.cadInput)}catch(error){return json(res,400,{error:'INVALID_CAD_INPUT',message:error.message})}
      await jobs.run(async()=>{
        await fs.writeFile(settingsFile+'.tmp',JSON.stringify({cadInput:config},null,2),'utf8');
        await fs.rename(settingsFile+'.tmp',settingsFile);savedCadInput=config;
      });
      return json(res,200,{cadInput:config});
    }
    if(req.method==='GET'&&req.url==='/api/system'){try{return json(res,200,await detectCad())}catch(error){return json(res,200,{available:false,installations:[],message:error.message})}}
    if(req.method==='POST'&&req.url==='/api/clear-local-data'){
      await readJson(req);
      return json(res,200,await jobs.run(()=>{
        if(activeScans)throw requestError(409,'請在掃描結束後清除紀錄。');
        return pruneLocalData(Infinity,true);
      }));
    }
    if(req.method==='POST'&&req.url==='/api/scan-config'){
      const {cadInput}=await readJson(req);
      let config;try{config=normalizeCadInput(cadInput)}catch(error){throw requestError(422,error.message)}
      const id=crypto.createHash('sha256').update(JSON.stringify(config)).digest('hex');
      scanConfigs.delete(id);scanConfigs.set(id,config);
      if(scanConfigs.size>64) scanConfigs.delete(scanConfigs.keys().next().value);
      return json(res,200,{configId:id});
    }
    if(req.method==='POST'&&req.url==='/api/open-diagnostics'){await openFolder(logDir);return json(res,200,{ok:true,path:logDir})}
    if(req.method==='POST'&&req.url==='/api/workbook'){
      const body=await receiveUpload(()=>readJson(req,50*1024*1024));
      return json(res,200,await jobs.run(()=>workbooks.open(body)));
    }
    if(req.method==='POST'&&req.url==='/api/release-workbook'){const {workbookId}=await readJson(req);workbooks.release(workbookId);return json(res,200,{ok:true})}
    if(req.method==='POST'&&req.url==='/api/preview'){const body=await readJson(req,50*1024*1024);return json(res,200,body.workbookId?workbooks.preview(body):buildPreview(body.scan,body.preset))}
    if(req.method==='POST'&&['/api/scan','/api/scan-file'].includes(req.url)){
      activeScans++;
      try{return await handleScan(req,res);}
      finally{activeScans--;}
    }
    if(req.method==='POST'&&req.url==='/api/generate'){
      const body=await readJson(req,50*1024*1024);
      if(body.workbookId || body.previewId)return json(res,200,await jobs.run(()=>workbooks.generate(body)));
      // Legacy direct exports also use the same inspected workbook and immutable plan.
      const prior=buildPreview(body.scan,body.preset);
      if(prior.issues.some(x=>x.severity==='error'))return json(res,422,{error:'VALIDATION_FAILED',issues:prior.issues});
      return await jobs.run(async()=>{
        const {workbookId}=await workbooks.open(body);
        try {
          const {previewId,issues}=workbooks.preview({...body,workbookId});
          if(!previewId)return json(res,422,{error:'VALIDATION_FAILED',issues});
          return json(res,200,await workbooks.generate({workbookId,previewId}));
        } finally {workbooks.release(workbookId)}
      });
    }
    json(res,404,{error:'NOT_FOUND'});
  }catch(error){if(!res.headersSent&&!res.destroyed)json(res,error.status||500,{error:error.code||'REQUEST_FAILED',message:error.message,...(error.sheets?{sheets:error.sheets}:{})})}
  finally{if(counted)active--;}
});

async function handleScan(req,res){
  const started=Date.now(),requestedId=String(req.headers['x-scan-id']||''),scanId=/^\d{8}-\d{6}-[A-Z0-9]{4}$/.test(requestedId)?requestedId:createScanId();
  let stage='REQUEST_RECEIVED',diagnosticLog=path.join(logDir,`scan_${scanId}_unknown.log`),workDir='';
  await appendDiagnostic(diagnosticLog,scanId,'API','REQUEST_RECEIVED',`applicationVersion=${applicationVersion} windows=${os.type()} ${os.release()} ${os.arch()}`);
  try{
    const raw=req.url==='/api/scan-file';
    const body=raw?null:await receiveUpload(()=>readJson(req,40*1024*1024));
    let uploadedName;
    try{uploadedName=raw?decodeURIComponent(req.headers['x-drawing-list-name']??''):body.fileName;}catch{throw requestError(400,'Invalid DWG filename.');}
    const fileName=safeName(uploadedName,'.dwg'),desiredLog=path.join(logDir,`scan_${scanId}_${safeLogName(fileName)}.log`);
    await fs.rename(diagnosticLog,desiredLog);diagnosticLog=desiredLog;
    const config=raw?scanConfigs.get(req.headers['x-drawing-list-config']):normalizeCadInput(body.cadInput??savedCadInput);
    if(!config)throw requestError(409,'CAD settings expired. Start the scan again.');
    const hash=crypto.createHash('sha256').update(scannerVersion).update(JSON.stringify(config));
    workDir=await fs.mkdtemp(path.join(os.tmpdir(),'drawing-list-'));
    const dwg=path.join(workDir,fileName),out=path.join(workDir,'scan.json');
    let size;
    if(raw){
      const handle=await fs.open(dwg,'wx');
      try{size=await receiveUpload(()=>readChunks(req,maxDwgBytes,async chunk=>{hash.update(chunk);await handle.writeFile(chunk)}));}
      finally{await handle.close();}
    }else{
      const bytes=Buffer.from(body.dataBase64,'base64');size=bytes.length;hash.update(bytes);await fs.writeFile(dwg,bytes);
    }
    if(!size)throw requestError(422,'The selected DWG is empty.');
    stage='FILE_ACCEPTED';await appendDiagnostic(diagnosticLog,scanId,'API',stage,`fileName=${fileName} size=${size} blockNames=${config.blockNames.join(',')}`);
    const key=hash.digest('hex'),cachePath=path.join(cacheDir,`${key}.json`);
    return await jobs.run(async()=>{
      if(res.destroyed)return;
      await fs.mkdir(cacheDir,{recursive:true});
      try{
        const cached=JSON.parse(await fs.readFile(cachePath,'utf8'));
        if(canReuseScan(cached)){
          normalizeScanResult(cached,config);cached.fileName=fileName;cached.cadInput=config;cached.cacheHit=true;cached.scanDurationMs=Date.now()-started;cached.diagnosticId=scanId;
          await appendDiagnostic(diagnosticLog,scanId,'API','RESULT_PARSE_OK','cacheHit=true JSONValid=true');
          await appendDiagnostic(diagnosticLog,scanId,'SCAN','BACKEND_PARSE_OK','cacheHit=true JSONValid=true');
          return await sendSuccessfulScan(res,cached,diagnosticLog,scanId,started);
        }
        await fs.rm(cachePath,{force:true});
      }catch(error){if(error.code!=='ENOENT')await appendDiagnostic(diagnosticLog,scanId,'SCAN','CACHE_SKIPPED',singleLine(error.message))}
      stage='SCANNER_START';await appendDiagnostic(diagnosticLog,scanId,'API',stage,`temporaryWorkingPath=${workDir} inputFullPath=${dwg}`);
      const configPath=path.join(workDir,'cad-input.json');await fs.writeFile(configPath,JSON.stringify(config),'utf8');
      const system=await detectCad();
      try {
        await runPowerShell(runner,['-Dwg',dwg,'-Output',out,'-DiagnosticLog',diagnosticLog,'-ScanId',scanId,'-ApplicationVersion',applicationVersion,'-ScanConfig',configPath],{timeout:Math.max(1,system.installations?.length||1)*610000+30000,env:{...process.env,DRAWING_LIST_CAD_INSTALLATIONS:JSON.stringify(system.installations??[])}});
      } catch(error){detected=null;throw error;}
      stage='SCANNER_COMPLETE';await appendDiagnostic(diagnosticLog,scanId,'API',stage,'workerExitCode=0');
      stage='RESULT_PARSE_BEGIN';await appendDiagnostic(diagnosticLog,scanId,'API',stage,`output=${out}`);await appendDiagnostic(diagnosticLog,scanId,'SCAN','BACKEND_PARSE_BEGIN',`output=${out}`);const outputStat=await fs.stat(out),result=normalizeScanResult(JSON.parse(await fs.readFile(out,'utf8')),config);result.cadInput=config;
      await appendDiagnostic(diagnosticLog,scanId,'OUTPUT','PARSE_OK',`JSONValid=true outputSize=${outputStat.size} scannerStatus=${result.status||'missing'}`);
      if(result.status!=='ok')throw new Error(`Scanner returned ${result.status}: ${result.error?.code||''} ${result.error?.message||''}`.trim());
      stage='RESULT_PARSE_OK';await appendDiagnostic(diagnosticLog,scanId,'API',stage,`JSONValid=true outputSize=${outputStat.size}`);await appendDiagnostic(diagnosticLog,scanId,'SCAN','BACKEND_PARSE_OK',`JSONValid=true outputSize=${outputStat.size}`);
      if(canReuseScan(result))await fs.writeFile(cachePath,JSON.stringify(result),'utf8');
      else await appendDiagnostic(diagnosticLog,scanId,'SCAN','CACHE_BYPASSED',`fieldEvaluation=${JSON.stringify(result.fieldEvaluation??null)}`);
      result.cacheHit=false;result.scanDurationMs=Date.now()-started;result.diagnosticId=scanId;return await sendSuccessfulScan(res,result,diagnosticLog,scanId,started);
    });
  }catch(error){
    await appendDiagnostic(diagnosticLog,scanId,'API ERROR',stage,`type=${error.name} message=${singleLine(error.message)} stack=${singleLine(error.stack)}`);
    await appendDiagnostic(diagnosticLog,scanId,'SCAN RESULT','FAILED',`stage=${stage} durationMs=${Date.now()-started}`);
    const message=error.status?error.message:/eBadDwgHeader/i.test(error.message)?'AutoCAD 無法讀取此檔案的 DWG 檔頭（eBadDwgHeader）。請在 AutoCAD 中開啟檢查，另存成新檔後重試。':/eInvalidDwgVersion/i.test(error.message)?'此 DWG 版本無法由目前的 AutoCAD 讀取。請另存為相容版本後重試。':'無法讀取此 DWG，請提供下方診斷編號以便排查。';
    return await sendFailedScan(res,{error:'DWG_SCAN_FAILED',message,diagnosticId:scanId},diagnosticLog,scanId,stage,started,error.status||500);
  }finally{if(workDir)await fs.rm(workDir,{recursive:true,force:true}).catch(()=>{})}
}

async function sendSuccessfulScan(res,result,diagnosticLog,scanId,started){
  const fieldErrors=(result.layouts??[]).flatMap(layout=>(layout.fieldErrors??[]).map(error=>({layout:layout.layout,...error})));
  if(fieldErrors.length)await appendDiagnostic(diagnosticLog,scanId,'FIELDS','EVALUATION_FAILED',JSON.stringify(fieldErrors));
  await appendDiagnostic(diagnosticLog,scanId,'API','API_RESPONSE_READY','httpStatus=200');
  await appendDiagnostic(diagnosticLog,scanId,'SCAN RESULT',fieldErrors.length?'FIELD_ERRORS':'SUCCESS','durationMs='+(Date.now()-started));
  if(!fieldErrors.length)await fs.rm(diagnosticLog,{force:true}).catch(()=>{});
  json(res,200,result);
}

async function sendFailedScan(res,result,diagnosticLog,scanId,stage,started,status){
  await appendDiagnostic(diagnosticLog,scanId,'API','API_RESPONSE_READY','httpStatus='+status+' failureStage='+stage+' durationMs='+(Date.now()-started));
  json(res,status,result);
}

server.listen(port,'127.0.0.1',()=>{
  const url='http://127.0.0.1:'+server.address().port;
  console.log('Drawing List Workbench: '+(process.env.DRAWING_LIST_SESSION?url:url+'/#session='+sessionToken));
});
// Edge may freeze an open tab for hours. The launcher owns the lifetime pipe
// and closes it after the last app window exits (also on launcher termination).
if(process.env.DRAWING_LIST_LAUNCHED==='1'){
  process.stdin.resume();
  process.stdin.once('end',()=>{
    server.close(()=>{
      const drained=setInterval(()=>{if(!active&&!jobs.count){clearInterval(drained);process.exit(0);}},200);
    });
  });
}
let lastPurge=Date.now();
setInterval(()=>{
  if(!active&&!jobs.count&&Date.now()-lastPurge>86400000){
    lastPurge=Date.now();jobs.run(()=>pruneLocalData(Date.now()-30*86400000,!process.env.DRAWING_LIST_DATA_DIR)).catch(()=>{});
  }
},60000).unref();

function detectCad(){
  if(!detected||Date.now()-detectedAt>300000){
    detectedAt=Date.now();
    detected=runPowerShell(runner,['-DetectOnly'],{timeout:45000,env:{...process.env,DRAWING_LIST_CAD_INSTALLATIONS:''}}).then(JSON.parse).catch(error=>{detected=null;throw error;});
  }
  return detected;
}
async function receiveUpload(read){
  if(receiving>=2 || jobs.count>=9)throw requestError(429,'上傳或掃描佇列已滿，請稍後重試。');
  receiving++;
  try{return await read();}finally{receiving--;}
}
async function pruneLocalData(before,includeLegacy=false){
  const cache=[cacheDir], logs=[logDir];
  if(includeLegacy){cache.push(path.join(root,'scan-cache'));logs.push(path.resolve(root,'..','logs','cad-diagnostics'));}
  let cacheFiles=0,logFiles=0;
  for(const dir of new Set(cache)) cacheFiles+=await pruneFiles(dir,/^[a-f0-9]{64}\.json$/i,before);
  for(const dir of new Set(logs)) logFiles+=await pruneFiles(dir,/^(?:scan_[\w.-]+\.log|autocad-diagnostic[\w.-]*\.txt)$/i,before);
  return {cacheFiles,logFiles};
}

function json(res,status,value){
  res.writeHead(status,{'content-type':'application/json; charset=utf-8','cache-control':'no-store','x-content-type-options':'nosniff'});
  res.end(JSON.stringify(value));
}
function safeName(name,ext){
  const value=path.basename(String(name||'')).replace(/[<>:"/\\|?*\x00-\x1f]/g,'_');
  if(path.extname(value).toLowerCase()!==ext||/^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])\./i.test(value))throw requestError(422,'Invalid DWG filename.');
  return value;
}
async function readChunks(req,limit,consume){
  const tooLarge=()=>requestError(413,'File exceeds the '+Math.round(limit/1048576)+' MiB request limit.');
  if(Number(req.headers['content-length'])>limit){req.resume();throw tooLarge();}
  let size=0;
  for await(const chunk of req.iterator({destroyOnReturn:false})){
    size+=chunk.length;
    if(size>limit){req.resume();throw tooLarge();}
    await consume(chunk);
  }
  return size;
}
async function readJson(req,limit=2*1024*1024){
  const chunks=[];await readChunks(req,limit,chunk=>{chunks.push(chunk)});
  try{const value=JSON.parse(Buffer.concat(chunks));if(!value||typeof value!=='object'||Array.isArray(value))throw Error();return value;}
  catch{throw requestError(400,'Invalid JSON request.');}
}
function createScanId(){const d=new Date(),p=n=>String(n).padStart(2,'0'),stamp=`${d.getFullYear()}${p(d.getMonth()+1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;return `${stamp}-${crypto.randomBytes(2).toString('hex').toUpperCase()}`}
function safeLogName(name){return path.basename(name,'.dwg').replace(/[^A-Za-z0-9._-]/g,'-').slice(0,60)||'drawing'}
function singleLine(value){return String(value??'').replace(/\s+/g,' ').slice(0,4000)}
async function appendDiagnostic(file,scanId,area,stage,detail=''){await fs.appendFile(file,`${new Date().toISOString()} [${scanId}] [${area}] ${stage}${detail?` | ${detail}`:''}\n`,'utf8')}
function openFolder(folder){return new Promise((resolve,reject)=>{const child=spawn('C:\\Windows\\explorer.exe',['/n,','/e,',folder],{detached:true,windowsHide:false,stdio:'ignore'});let settled=false;child.once('error',error=>{if(!settled){settled=true;reject(new Error(`Unable to open the diagnostic folder: ${error.message}`))}});child.once('spawn',()=>{if(!settled){settled=true;child.unref();resolve()}})})}
