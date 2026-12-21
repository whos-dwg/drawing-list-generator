import {spawn} from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';

export const requestError = (status,message) => Object.assign(new Error(message),{status});
export const maxDwgBytes = 512 * 1024 * 1024;
const mime = {'.html':'text/html; charset=utf-8','.css':'text/css; charset=utf-8','.js':'text/javascript; charset=utf-8','.mjs':'text/javascript; charset=utf-8','.json':'application/json','.png':'image/png'};

export function checkRequest(req, port, token) {
  const host=req.headers.host;
  if (host !== '127.0.0.1:'+port && host !== 'localhost:'+port) throw requestError(403,'Unknown local host.');
  if (req.headers.origin !== undefined && req.headers.origin !== 'http://'+host) throw requestError(403,'Open the application from its launcher.');
  if (!req.url.startsWith('/api/')) return;
  const supplied=req.headers['x-drawing-list-token'];
  if (typeof supplied !== 'string' || !/^[0-9a-f]{64}$/.test(supplied) ||
      !crypto.timingSafeEqual(Buffer.from(token),Buffer.from(supplied))) throw requestError(403,'Reopen DrawingList.exe to start a session.');
  if (req.headers['sec-fetch-site'] && !['same-origin','none'].includes(req.headers['sec-fetch-site'])) throw requestError(403,'Invalid request origin.');
  if (req.method==='POST') {
    const expected=req.url==='/api/scan-file'?'application/octet-stream':'application/json';
    if (req.headers['content-type']?.split(';')[0].trim().toLowerCase()!==expected) throw requestError(415,'Expected '+expected+'.');
  }
}

export async function servePublic(req,res,root) {
  let pathname;
  try {pathname=decodeURIComponent(req.url.split('?')[0]);}
  catch {throw requestError(400,'Invalid resource name.');}
  const parts=pathname==='/'?['index.html']:pathname.slice(1).split('/');
  if (parts.some(part=>!part || part==='..' || part==='.' || /[\\:\x00-\x1f]/.test(part))) throw requestError(400,'Invalid resource path.');
  try {
    const file=await fs.realpath(path.join(root,...parts)),relative=path.relative(await fs.realpath(root),file);
    if (!relative || relative==='..' || relative.startsWith('..'+path.sep) || path.isAbsolute(relative)) throw requestError(403,'Invalid resource path.');
    const body=await fs.readFile(file);
    res.writeHead(200,{'content-type':mime[path.extname(file)]||'application/octet-stream','cache-control':'no-store','x-content-type-options':'nosniff','referrer-policy':'no-referrer','x-frame-options':'DENY',
      'content-security-policy':"default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'"});
    res.end(body);
  } catch(error) {if(error.status) throw error; throw requestError(404,'Resource not found.');}
}

// Count only generated regular files. Leave unrelated files and linked directories alone.
export async function pruneFiles(directory, pattern, before=Infinity) {
  const skip=error=>error.code==='ENOENT' || (Number.isFinite(before) && ['EPERM','EACCES','EBUSY'].includes(error.code));
  let entries;
  try {
    if ((await fs.lstat(directory)).isSymbolicLink()) return 0;
    entries=await fs.readdir(directory,{withFileTypes:true});
  } catch(error) {if(skip(error))return 0;throw error;}
  let count=0;
  for (const entry of entries) {
    if (!entry.isFile() || !pattern.test(entry.name)) continue;
    const filename=path.join(directory,entry.name);
    try {
      if ((await fs.lstat(filename)).mtimeMs>before) continue;
      await fs.unlink(filename);
      count++;
    } catch(error) {if(!skip(error))throw error;}
  }
  return count;
}

// Native automation is serial, even when several tabs submit at once.
export function createJobQueue(maxPending=8) {
  let tail=Promise.resolve(), count=0;
  return {
    get count(){return count;},
    run(work){
      if(count>maxPending) return Promise.reject(requestError(429,'工作佇列已滿，請稍後重試。'));
      count++;
      const job=tail.then(work).finally(()=>{count--;});
      tail=job.catch(()=>{});
      return job;
    }
  };
}

export function runPowerShell(script,args,{timeout=120000,env=process.env}={}) {
  return new Promise((resolve,reject)=>{
    const workerEnv={...env};
    delete workerEnv.DRAWING_LIST_SESSION;
    const child=spawn(path.join(process.env.SystemRoot,'System32','WindowsPowerShell','v1.0','powershell.exe'),['-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',script,...args],{windowsHide:true,env:workerEnv,stdio:['ignore','pipe','pipe']});
    let stdout='',stderr='',timedOut=false;
    child.stdout.setEncoding('utf8'); child.stderr.setEncoding('utf8');
    child.stdout.on('data',chunk=>{stdout=(stdout+chunk).slice(-1024*1024);});
    child.stderr.on('data',chunk=>{stderr=(stderr+chunk).slice(-1024*1024);});
    const timer=setTimeout(()=>{
      timedOut=true;
      if(child.exitCode!==null || !child.pid)return;
      const killer=spawn(path.join(process.env.SystemRoot,'System32','taskkill.exe'),['/PID',String(child.pid),'/T','/F'],{stdio:'ignore',windowsHide:true});
      const stop=()=>{if(child.exitCode===null)child.kill();};
      killer.once('error',stop); killer.once('close',stop);
    },timeout);
    child.once('error',err=>{clearTimeout(timer);reject(err);});
    child.once('close',code=>{
      clearTimeout(timer);
      if(timedOut)return reject(requestError(504,'工作逾時，請重試或查看診斷紀錄。'));
      if(code===0)return resolve(stdout.trim());
      reject(Object.assign(new Error(stderr.trim()||'Local worker exited with '+code),{exitCode:code,stdout,stderr}));
    });
  });
}
