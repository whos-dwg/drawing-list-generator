import {completeFrames, frameGroups, layoutKey, maxDrawingBytes, mergeFiles, scanBatch} from './batch-scan.mjs';

let scanData=null,preset=null,excelFile=null,selectedDwgFiles=[],hasBlockingIssues=false,cadInputDirty=false,isBusy=false;
let successfulScans=[],scanFailures=[],lastScanConfig=null;
let partialConfirmed=false;
let workbookRequest=null,reviewedPlan=null,previewVersion=0,previewTimer;
const attributeLabels={DWG_NUMBER:'圖號 / Drawing number',DRAWING_TITLE_1:'圖名 1 / Title 1',DRAWING_TITLE_2:'圖名 2 / Title 2',DRAWING_TITLE_3:'圖名 3 / Title 3',DRAWING_TITLE_4:'圖名 4 / Title 4'};
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

const sessionFragment=new URLSearchParams(location.hash.slice(1)).get('session');
if(sessionFragment!==null){
  history.replaceState(null,'',location.pathname+location.search);
  if(/^[a-f0-9]{64}$/.test(sessionFragment))sessionStorage.setItem('drawing-list-session',sessionFragment);
}
const sessionToken=sessionStorage.getItem('drawing-list-session')||'';
const sessionHeaders={'X-Drawing-List-Token':sessionToken};
if(!sessionToken){$('cadStatus').textContent='請從 DrawingList.exe 開啟';$('systemStatus').textContent='● 需要啟動器';$('scan').disabled=true}
else Promise.all([api('/api/preset'),api('/api/system')]).then(([p,s])=>{
  preset=p;renderAdmin();
  $('cadStatus').textContent=s.available?`AUTOCAD ${s.selectedVersion} READY`:'NO SUPPORTED AUTOCAD FOUND';
}).catch(error=>{$('cadStatus').textContent=error.status===403?'請從 DrawingList.exe 重新開啟':error.message;$('systemStatus').textContent='● STARTUP FAILED';$('scan').disabled=true});
if(sessionToken)setInterval(()=>api('/api/heartbeat').catch(()=>{}),30000);

$('adminToggle').onclick=()=>{
  $('admin').classList.toggle('hidden');
  $('adminToggle').textContent=$('admin').classList.contains('hidden')?'ADMIN SETTINGS':'CLOSE ADMIN SETTINGS';
};
$('dwg').onchange=e=>setDrawingFiles([...e.target.files]);
$('dwgAdd').onchange=e=>setDrawingFiles(mergeFiles(selectedDwgFiles,[...e.target.files]));
$('addDwg').onclick=()=>{$('dwgAdd').value='';$('dwgAdd').click()};
$('reimport').onclick=()=>{
  invalidatePreview();forgetWorkbook();
  selectedDwgFiles=[];scanData=null;excelFile=null;hasBlockingIssues=false;
  successfulScans=[];scanFailures=[];lastScanConfig=null;partialConfirmed=false;renderBatchFiles();
  $('dwg').value='';$('dwgAdd').value='';$('xlsx').value='';$('workspace').classList.add('hidden');
  updateDwgLabel();$('xlsxName').textContent='SELECT AN EXCEL TEMPLATE';renderDiscoveredBlocks();busy(false,'READY');
};
$('xlsx').onchange=e=>{
  forgetWorkbook();excelFile=e.target.files[0];$('xlsxName').textContent=excelFile?.name||'SELECT AN EXCEL TEMPLATE';
  invalidatePreview();if(scanData&&excelFile)void buildExcelPreview();
};

function setDrawingFiles(files){
  if(files.length===selectedDwgFiles.length&&files.every((file,i)=>file===selectedDwgFiles[i]))return;
  selectedDwgFiles=files;updateDwgLabel();invalidatePreview();
  if(scanData||lastScanConfig){
    scanData=null;successfulScans=[];scanFailures=[];lastScanConfig=null;hasBlockingIssues=false;
    $('workspace').classList.add('hidden');renderDiscoveredBlocks();busy(false,'SCAN REQUIRED');
  }
  partialConfirmed=false;renderBatchFiles();
}

$('scan').onclick=()=>runScan(false);
$('retryFailed').onclick=()=>runScan(true);
$('partialBatch').onchange=()=>{
  partialConfirmed=$('partialBatch').checked;
  if(scanData){scanData.batchReview.confirmed=partialConfirmed;void buildExcelPreview()}
};

async function runScan(retry){
  if(!preset)return alert('The application is still starting. Please wait.');
  if(!selectedDwgFiles.length)return alert('Select at least one DWG file.');
  if(!excelFile)return alert('Select an Excel template.');
  const files=retry?scanFailures.map(entry=>entry.file):[...selectedDwgFiles];
  if(!files.length)return;
  syncPreset();invalidatePreview();busy(true,`SCANNING 0/${files.length}`);
  try{
    if(cadInputDirty)await saveCadInput();
    if(retry&&!canRetry())throw new Error('Block selection changed. Scan all drawings again.');
    if(!retry){successfulScans=[];scanFailures=[];scanData=null;hasBlockingIssues=false;$('workspace').classList.add('hidden');}
    partialConfirmed=false;
    if(scanData?.batchReview)scanData.batchReview.confirmed=false;
    lastScanConfig=structuredClone(preset.cadInput);renderBatchFiles();
    const {configId}=await api('/api/scan-config',{cadInput:lastScanConfig});
    const batch=await scanBatch(files,async file=>{
      if(file.size>maxDrawingBytes)throw new Error('此 DWG 超過單檔 512 MiB 上限。');
      return uploadDrawing(file,configId);
    },progress=>busy(true,`SCANNED ${progress.completed}/${progress.total}${progress.failed?` · ${progress.failed} FAILED`:''}`));
    for(const entry of batch.successes){successfulScans=successfulScans.filter(previous=>previous.file!==entry.file);successfulScans.push(entry);}
    successfulScans.sort((a,b)=>selectedDwgFiles.indexOf(a.file)-selectedDwgFiles.indexOf(b.file));
    scanFailures=batch.failures;
    renderBatchFiles();
    if(!successfulScans.length){hasBlockingIssues=true;return;}
    const previousRows=new Map((scanData?.layouts??[]).map(row=>[JSON.stringify([layoutKey(row),row.frameId]),row]));
    const scans=successfulScans.map(entry=>entry.result);
    scanData={
      fileName:scans.length===1?scans[0].fileName:`${scans.length} DWG files`,
      files:scans.map(x=>x.fileName),cacheHits:scans.filter(x=>x.cacheHit).length,
      batchReview:{failedFiles:scanFailures.map(({file})=>({fileName:file.name,sourceKey:fileKey(file)})),confirmed:partialConfirmed},
      cadInput:scans[0]?.cadInput??preset.cadInput,blocks:scans.flatMap(scan=>scan.blocks??[]),
      totalScanMs:scans.reduce((sum,x)=>sum+(x.scanDurationMs||0),0),
      layouts:successfulScans.flatMap(({file,result:scan})=>(scan.layouts??[]).map(layout=>{
        const row={...layout,fileName:scan.fileName,cacheHit:scan.cacheHit,sourceKey:fileKey(file)};
        const previous=previousRows.get(JSON.stringify([layoutKey(row),row.frameId]));
        if(previous) return {...row,included:previous.included,frameSelectionConfirmed:previous.frameSelectionConfirmed,categoryOverride:previous.categoryOverride,categoryConfirmed:previous.categoryConfirmed};
        if(row.titleBlockCount>1||row.warnings?.includes('MULTIPLE_TITLE_BLOCKS'))row.included=false;
        return row;
      }))
    };
    renderDiscoveredBlocks();renderScan();$('workspace').classList.remove('hidden');await buildExcelPreview();$('workspace').scrollIntoView({behavior:'smooth'});
  }catch(e){alert(friendlyError(e.message,e.diagnosticId))}finally{busy(false,scanFailures.length?`PARTIAL · ${successfulScans.length} OK / ${scanFailures.length} FAILED`:hasBlockingIssues?'REVIEW REQUIRED':'READY')}
}

function fileKey(file){return '檔案 '+(selectedDwgFiles.indexOf(file)+1)}
function canRetry(){return scanFailures.length>0&&lastScanConfig&&JSON.stringify([...lastScanConfig.blockNames].sort())===JSON.stringify([...(preset?.cadInput?.blockNames??[])].sort())}
function renderBatchFiles(){
  $('batchScanStatus').classList.toggle('hidden',!selectedDwgFiles.length);
  $('batchScanStatus').classList.toggle('has-failures',scanFailures.length>0);
  $('batchScanSummary').textContent=`已選 ${selectedDwgFiles.length} 個 DWG　·　已讀取 ${successfulScans.length}　·　失敗 ${scanFailures.length}`;
  $('retryFailed').classList.toggle('hidden',!scanFailures.length);
  $('partialBatchLabel').classList.toggle('hidden',!scanFailures.length||!successfulScans.length);
  $('partialBatch').checked=partialConfirmed;
  if(scanFailures.length)$('batchDetails').open=true;
  const failures=new Map(scanFailures.map(({file,error})=>[file,error]));
  const successes=new Map(successfulScans.map(({file,result})=>[file,result]));
  const picked=new Map();
  for(const row of scanData?.layouts??[])if(row.included)picked.set(row.sourceKey,(picked.get(row.sourceKey)??0)+1);
  $('batchFiles').innerHTML=selectedDwgFiles.map((file,index)=>{
    const error=failures.get(file),scan=successes.get(file);
    const scanned=['已讀取',scan?.cadVersion?'AutoCAD '+scan.cadVersion:'',scan?.cacheHit?'快取':''];
    if(scan&&scanData)scanned.push(`本次勾選 ${picked.get(fileKey(file))??0} 張`);
    const state=error?'讀取失敗 · '+(error.message||'請重試'):scan?scanned.filter(Boolean).join(' · '):'待掃描';
    return `<li><b>${index+1}. ${esc(file.name)}</b><span>${esc(state)}</span>${error?.diagnosticId?`<small>${esc(error.diagnosticId)}</small>`:''}<button type="button" class="remove-file" data-remove-file="${index}" aria-label="移除檔案 ${index+1} ${esc(file.name)}" ${isBusy?'disabled':''}>移除</button></li>`;
  }).join('');
  $('batchFiles').querySelectorAll('[data-remove-file]').forEach(button=>button.onclick=()=>{
    const remove=Number(button.dataset.removeFile);
    setDrawingFiles(selectedDwgFiles.filter((_,index)=>index!==remove));
    $('dwg').value='';
  });
}

function renderScan(){
  const layouts=scanData.layouts??[],categoryOptions=(preset.classificationOrder??[]).map(name=>`<option value="${esc(name)}">${esc(name)}</option>`).join('');
  renderBatchFiles();
  const groups=frameGroups(layouts);
  const count=new Set(layouts.map(layoutKey)).size;
  $('metrics').innerHTML=`<span>${scanData.files?.length??1} FILES</span><span>${count} LAYOUTS</span><span>${layouts.filter(x=>x.included).length} SELECTED</span><span>${scanData.cacheHits??0} CACHED</span>`;
  $('cadRows').innerHTML=layouts.map((x,i)=>{
    const warnings=(x.warnings??[]).filter(code=>code!=='MULTIPLE_TITLE_BLOCKS');
    const indices=groups.get(layoutKey(x));
    const incomplete=indices&&!completeFrames(indices.map(index=>layouts[index]));
    let review='';
    if(indices?.[0]===i){
      const selected=indices.filter(index=>layouts[index].included).length;
      const confirmed=indices.every(index=>layouts[index].frameSelectionConfirmed);
      const action=selected?`確認採用 ${selected} 個圖框`:'確認略過此配置';
      review=`<tr class="frame-review"><td colspan="7"><div><strong>${esc(x.fileName)} / ${esc(x.layout)}</strong><span>${incomplete?'目前的掃描器未列出全部圖框，請重新掃描或略過此配置。':`找到 ${x.titleBlockCount} 個圖框，請勾選要出圖的列。`}</span>${confirmed?`<b>已確認 · ${selected} 個圖框</b>`:`<button type="button" class="utility compact" data-confirm-frames="${i}">${action}</button>`}</div></td></tr>`;
    }
    return review+`<tr id="drawing-row-${i}">
      <td><input type="checkbox" aria-label="納入 ${esc(x.layout)} ${esc(x.frameId??'')}" data-include="${i}" ${x.included?'checked':''} ${incomplete?'data-unavailable disabled':''}></td>
      <td>${x.layoutIndex}</td>
      <td><b>${esc(x.layout)}</b><small class="file-tag">${esc(x.sourceKey)} · ${esc(x.fileName||'')} · ${x.cacheHit?'CACHE':'CAD'}</small>${indices?`<small class="file-tag">圖框 ${esc(x.frameIndex??'?')} · ${esc(x.titleBlock)} · ${esc(x.frameId??'未知')}</small>`:''}</td>
      <td>${esc(x.attributes?.DWG_NUMBER)}</td>
      <td class="title">${esc(['DRAWING_TITLE_1','DRAWING_TITLE_3','DRAWING_TITLE_2','DRAWING_TITLE_4'].map(k=>x.attributes?.[k]).filter(Boolean).join(' / '))}</td>
      <td id="category-cell-${i}" class="classification-cell pending"><select data-category-index="${i}" aria-label="Classification for ${esc(x.layout)}" disabled>${categoryOptions}</select><div class="classification-actions"><button type="button" data-confirm-category="${i}" class="category-confirm hidden">CONFIRM OTHER</button><button type="button" data-auto-category="${i}" class="category-auto hidden">↺ AUTO</button></div><small id="category-note-${i}">ANALYZING…</small></td>
      <td id="status-${i}" class="status ${warnings.length?'warn':''}">${warnings.length?esc(warnings.join(', ')):'READY'}</td>
    </tr><tr data-detail-for="${i}"><td></td><td colspan="6"><details><summary>VIEW TITLE BLOCK DATA</summary><small class="cad-block-source">BLOCK: ${esc(x.titleBlock||'')}</small><pre>${esc(JSON.stringify(x.rawAttributes??x.attributes,null,2))}</pre></details></td></tr>`;
  }).join('');
  document.querySelectorAll('[data-include]').forEach(el=>el.onchange=async()=>{
    const row=layouts[+el.dataset.include];row.included=el.checked;
    for(const index of groups.get(layoutKey(row))??[])layouts[index].frameSelectionConfirmed=false;
    renderScan();await buildExcelPreview();
  });
  document.querySelectorAll('[data-confirm-frames]').forEach(button=>button.onclick=async()=>{
    const row=layouts[+button.dataset.confirmFrames];
    for(const index of groups.get(layoutKey(row)))layouts[index].frameSelectionConfirmed=true;
    renderScan();await buildExcelPreview();
  });
  document.querySelectorAll('[data-category-index]').forEach(el=>el.onchange=async()=>{
    const row=scanData.layouts[+el.dataset.categoryIndex];row.categoryOverride=el.value;row.categoryConfirmed=true;await buildExcelPreview();
  });
  document.querySelectorAll('[data-confirm-category]').forEach(button=>button.onclick=async()=>{
    const row=scanData.layouts[+button.dataset.confirmCategory];row.categoryOverride=preset.defaultCategory||'OTHER DRAWINGS';row.categoryConfirmed=true;await buildExcelPreview();
  });
  document.querySelectorAll('[data-auto-category]').forEach(button=>button.onclick=async()=>{
    const row=scanData.layouts[+button.dataset.autoCategory];delete row.categoryOverride;delete row.categoryConfirmed;await buildExcelPreview();
  });
}

function renderAdmin(){
  if(!preset)return;
  $('worksheet').value=preset.targetWorksheet;$('sheetSize').value=preset.sheetSize||'A1';$('batch').checked=preset.issuedThisBatch!==false;
  $('fields').innerHTML=preset.outputFields.map((f,i)=>`<div class="field"><span>${esc(f.name)}</span><input aria-label="Start cell" data-cell="${i}" value="${esc(f.startCell)}"><input aria-label="Formula" data-formula="${i}" value="${esc(f.formula)}"></div>`).join('');
  $('classification').textContent=JSON.stringify({titleRules:preset.classificationRules,numberCodeRules:preset.numberClassificationRules},null,2);
  renderCadInput();
}

function renderCadInput(){
  const config=preset.cadInput;
  $('blockNames').value=config.blockNames.join(', ');
  $('attributeMapping').innerHTML=Object.entries(attributeLabels).map(([tag,label])=>`<label class="cad-attribute-field"><span>${esc(label)}<code>{${tag}}</code></span><input data-attribute-tag="${tag}" aria-label="${esc(label)}" list="attributeSuggestions" value="${esc(config.attributeMap[tag]??'')}" placeholder="${tag==='DWG_NUMBER'?'必填：來源屬性標籤':'可留空'}" autocomplete="off"></label>`).join('');
  document.querySelectorAll('[data-attribute-tag]').forEach(input=>{input.oninput=markCadInputDirty;input.disabled=isBusy});
  $('blockNames').oninput=()=>{markCadInputDirty();renderAttributeSuggestions()};
  renderAttributeSuggestions();
}

function markCadInputDirty(){
  cadInputDirty=true;invalidatePreview();$('retryFailed').disabled=true;
  setCadInputStatus('設定已變更；請儲存，或直接按 SCAN DRAWINGS 套用。');
}

function readCadInput(){
  return {blockNames:$('blockNames').value,attributeMap:Object.fromEntries([...document.querySelectorAll('[data-attribute-tag]')].map(input=>[input.dataset.attributeTag,input.value]))};
}

function setCadInputStatus(text,state=''){$('cadInputStatus').textContent=text;$('cadInputStatus').className=state}

async function saveCadInput(config=readCadInput()){
  const result=await api('/api/cad-input',{cadInput:config});
  if(JSON.stringify(preset.cadInput.attributeMap)!==JSON.stringify(result.cadInput.attributeMap)){
    for(const row of scanData?.layouts??[])delete row.frameSelectionConfirmed;
  }
  preset.cadInput=result.cadInput;cadInputDirty=false;renderCadInput();
  setCadInputStatus('已儲存。更換圖塊名稱後，請重新掃描；只更換屬性會立即更新預覽。','saved');
}

$('saveCadInput').onclick=async()=>{
  busy(true,'SAVING INPUT');
  try{await saveCadInput();if(scanData)await buildExcelPreview()}catch(error){setCadInputStatus(error.message,'error')}finally{busy(false,hasBlockingIssues?'REVIEW REQUIRED':'READY')}
};
$('resetCadInput').onclick=async()=>{
  busy(true,'RESETTING INPUT');
  try{await saveCadInput({});if(scanData)await buildExcelPreview()}catch(error){setCadInputStatus(error.message,'error')}finally{busy(false,hasBlockingIssues?'REVIEW REQUIRED':'READY')}
};

function renderDiscoveredBlocks(){
  const blocks=new Map();
  for(const block of scanData?.blocks??[]){
    const key=block.name.toUpperCase(),existing=blocks.get(key)??{name:block.name,count:0,tags:new Set()};
    existing.count+=block.count??0;for(const tag of block.tags??[])existing.tags.add(tag);blocks.set(key,existing);
  }
  const available=[...blocks.values()].sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));
  $('blockSuggestions').innerHTML=available.map(block=>`<option value="${esc(block.name)}"></option>`).join('');
  $('discoveredHint').textContent=available.length?'點選圖塊名稱可套入設定；儲存後重新掃描。下列為配置空間中的圖塊。':'尚未找到圖塊；請先掃描 DWG。';
  $('discoveredBlocks').innerHTML=available.map(block=>`<div class="discovered-block"><button type="button" data-use-block="${esc(block.name)}">${esc(block.name)} (${block.count})</button><small>${esc([...block.tags].sort().join(' · ')||'無屬性標籤')}</small></div>`).join('');
  document.querySelectorAll('[data-use-block]').forEach(button=>button.onclick=()=>{$('blockNames').value=button.dataset.useBlock;markCadInputDirty();renderAttributeSuggestions();$('blockNames').focus()});
  renderAttributeSuggestions();
}

function renderAttributeSuggestions(){
  const names=$('blockNames').value.split(/[,;，；\r\n]+/).map(value=>value.trim().toUpperCase());
  const tags=new Set((scanData?.blocks??[]).filter(block=>names.includes(block.name.toUpperCase())).flatMap(block=>block.tags??[]));
  for(const layout of scanData?.layouts??[])for(const tag of Object.keys(layout.rawAttributes??layout.attributes??{}))tags.add(tag);
  $('attributeSuggestions').innerHTML=[...tags].sort().map(tag=>`<option value="${esc(tag)}"></option>`).join('');
}

function invalidatePreview(){
  clearTimeout(previewTimer);reviewedPlan=null;$('generate').disabled=true;
  $('worksheetChoices').replaceChildren();$('worksheetChoices').classList.add('hidden');
  $('registerSummary').textContent='預覽待更新';$('previewRows').replaceChildren();$('registerColumns').replaceChildren();
  return ++previewVersion;
}

function forgetWorkbook(){
  const previous=workbookRequest;workbookRequest=null;
  if(previous)previous.promise.then(({workbookId})=>api('/api/release-workbook',{workbookId})).catch(()=>{});
}

function inspectWorkbook(file,config){
  const key=JSON.stringify([config.targetWorksheet,config.outputFields.map(f=>[f.name,f.startCell])]);
  if(workbookRequest?.file===file&&workbookRequest.key===key)return workbookRequest.promise;
  forgetWorkbook();
  const promise=base64(file).then(templateBase64=>api('/api/workbook',{templateFileName:file.name,templateBase64,preset:config}));
  workbookRequest={file,key,promise};
  promise.catch(()=>{if(workbookRequest?.promise===promise)workbookRequest=null});
  return promise;
}

function outputOptionsChanged(){
  invalidatePreview();
  if(scanData&&excelFile&&!cadInputDirty)previewTimer=setTimeout(buildExcelPreview,400);
}
for(const id of ['sheetSize','batch','worksheet','fields'])$(id).addEventListener('input',outputOptionsChanged);
$('refreshPreview').onclick=()=>buildExcelPreview();

async function buildExcelPreview(){
  const version=invalidatePreview();
  if(!scanData||!excelFile||cadInputDirty)return;
  syncPreset();
  const config=structuredClone(preset);
  $('registerSummary').textContent='正在核對活頁簿與本次圖紙…';
  try{
    const {workbookId}=await inspectWorkbook(excelFile,config);
    if(version!==previewVersion)return;
    const result=await api('/api/preview',{scan:scanData,preset:config,workbookId});
    if(version!==previewVersion)return;
    if(result.layouts)scanData.layouts=result.layouts;
    renderScan();
    hasBlockingIssues=result.issues.some(x=>x.severity==='error');
    renderIssues(result.issues);applyClassifications(result.classifications??[]);applyIssueStatuses(result.issues);
    if(!hasBlockingIssues&&result.previewId){
      renderRegister(result,config);
      reviewedPlan={workbookId,previewId:result.previewId};
    }else $('registerSummary').textContent='請先處理上方的驗證項目，再確認出圖紀錄。';
    $('generate').disabled=isBusy||!reviewedPlan||cadInputDirty;
    if(!isBusy)$('systemStatus').textContent=hasBlockingIssues?'● REVIEW REQUIRED':'● READY';
  }catch(error){
    if(version!==previewVersion)return;
    if(error.status===409)forgetWorkbook();
    hasBlockingIssues=true;$('registerSummary').textContent='無法建立 Excel 預覽：'+error.message;
    if(!isBusy)$('systemStatus').textContent='● REVIEW REQUIRED';
    if(error.code==='WORKSHEET_NOT_FOUND'&&Array.isArray(error.sheets)){
      const choices=$('worksheetChoices');choices.classList.remove('hidden');
      choices.textContent='選擇此活頁簿的工作表';
      for(const name of error.sheets){
        const button=document.createElement('button');button.type='button';button.className='utility compact';button.textContent=name;
        button.onclick=()=>{$('worksheet').value=name;void buildExcelPreview()};
        choices.append(button);
      }
    }
    try{
      const fallback=await api('/api/preview',{scan:scanData,preset:config});
      if(version!==previewVersion)return;
      if(fallback.layouts)scanData.layouts=fallback.layouts;
      renderScan();
      const workbookIssue={severity:'error',code:error.code||'WORKBOOK_ERROR',message:error.message};
      const combinedIssues=[workbookIssue,...(fallback.issues??[])];
      renderIssues(combinedIssues);applyClassifications(fallback.classifications??[]);applyIssueStatuses(fallback.issues??[]);
    }catch{}
  }
}

function renderRegister({register,rows},config){
  const states=register.counts;
  const labels=new Map(config.outputFields.map(field=>[field.startCell.trim().toUpperCase().match(/^[A-Z]+/)[0],field.name]));
  const ordered=[...new Set([...'ABCDEFGHIJKL',...labels.keys(),...register.batchColumns])].sort((a,b)=>a.length-b.length||a.localeCompare(b));
  labels.delete(register.columns.batch);
  if(register.currentBatchColumn)labels.set(register.currentBatchColumn,'本次');
  $('registerSummary').textContent=`${register.worksheet}　·　${register.currentBatchColumn?`本次欄 ${register.currentBatchColumn}`:'本次不標記發行欄'}　·　新增 ${states.new} 張　重發 ${states.reissued} 張　僅保留 ${states.retained} 張`;
  $('registerColumns').innerHTML='<th scope="col">列</th>'+ordered.map(c=>`<th scope="col">${esc(c)}${labels.has(c)?' · '+esc(labels.get(c)):''}</th>`).join('');
  const displayRows=rows.map((row,i)=>({...row,n:register.startRow+i}));
  if(register.purpose){
    const {startRow,endRow,tenderRow,printColumn,lines}=register.purpose;
    const mark=register.currentBatchColumn ? '投標 '+register.currentBatchColumn+tenderRow+' ✓' : '本次不標記投標';
    $('registerSummary').textContent+='　·　'+mark+'　·　列印 A1:'+printColumn+endRow;
    for(let i=5;i>0;i--)displayRows.push({kind:'blank',n:startRow-i,cells:{}});
    lines.forEach((line,i)=>{
      const n=startRow+i;
      const cells=Object.fromEntries(Object.entries(line).map(([c,v])=>[c+n,v]));
      displayRows.push({kind:i===0?'purpose-heading':i===2?'tender':'purpose',n,cells});
    });
  }
  $('previewRows').innerHTML=displayRows.map(r=>{
    const n=r.n;
    return `<tr class="${r.kind}"><th scope="row">${n}</th>${ordered.map(col=>{
      const band=r.kind==='category'?' class="category-band"':'';
      return `<td${band}${col===register.columns.title?' data-role="title"':''}>${esc(r.cells[col+n]??'')}</td>`;
    }).join('')}</tr>`;
  }).join('');
}

function applyClassifications(items){
  for(const item of items){
    const cell=$(`category-cell-${item.scanIndex}`),select=document.querySelector(`[data-category-index="${item.scanIndex}"]`),note=$(`category-note-${item.scanIndex}`),confirm=document.querySelector(`[data-confirm-category="${item.scanIndex}"]`),auto=document.querySelector(`[data-auto-category="${item.scanIndex}"]`);
    if(!cell||!select)continue;
    select.disabled=false;select.value=item.category;select.title=item.reason||'';
    cell.className=`classification-cell ${item.needsConfirmation?'needs-review':item.manual?'manual':'verified'}`;
    note.textContent=item.needsConfirmation?`REVIEW · ${item.reason}`:item.manual?`MANUAL · ${item.reason}`:`AUTO ${String(item.confidence||'').toUpperCase()} · ${item.reason}`;
    confirm.classList.toggle('hidden',!item.needsConfirmation);auto.classList.toggle('hidden',!item.manual);
  }
}

$('generate').onclick=async()=>{
  if(!reviewedPlan||isBusy||cadInputDirty)return;
  busy(true,'GENERATING');
  try{
    const out=await api('/api/generate',reviewedPlan);
    const bytes=Uint8Array.from(atob(out.dataBase64),c=>c.charCodeAt(0));
    const url=URL.createObjectURL(new Blob([bytes],{type:out.mimeType}));
    const a=document.createElement('a');a.href=url;a.download=out.fileName;a.click();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
  }catch(e){if(e.status===409){forgetWorkbook();invalidatePreview();hasBlockingIssues=true}alert(`Unable to generate the drawing list.\n\n${e.message}`)}finally{busy(false,hasBlockingIssues?'REVIEW REQUIRED':'READY')}
};

function syncPreset(){
  if(!preset)return;
  preset.targetWorksheet=$('worksheet').value;preset.sheetSize=$('sheetSize').value.trim()||'A1';preset.issuedThisBatch=$('batch').checked;
  document.querySelectorAll('[data-cell]').forEach(x=>preset.outputFields[+x.dataset.cell].startCell=x.value);
  document.querySelectorAll('[data-formula]').forEach(x=>preset.outputFields[+x.dataset.formula].formula=x.value);
}

function renderIssues(items){
  $('issues').innerHTML=items.map(x=>{
    if(x.code==='DUPLICATE_DWG_NUMBER')return `<button type="button" class="issue issue-jump ${x.severity}" data-jump-rows="${esc(x.scanIndices.join(','))}" title="${esc(`FOUND IN:\n${(x.sources??[]).join('\n')}`)}"><b>ACTION REQUIRED:</b> ${esc(x.message)}<span>VIEW ROWS ↓</span></button>`;
    if((x.code==='UNCONFIRMED_TITLE_BLOCKS'||x.code==='INCOMPLETE_FRAME_CANDIDATES')&&Array.isArray(x.scanIndices)&&x.scanIndices.length)return `<button type="button" class="issue issue-jump ${x.severity}" data-jump-rows="${esc(x.scanIndices.join(','))}"><b>ACTION REQUIRED:</b> ${esc(x.message)}<span>VIEW FRAMES ↓</span></button>`;
    if(x.code==='UNCONFIRMED_CLASSIFICATION')return `<button type="button" class="issue issue-jump ${x.severity}" data-jump-index="${x.scanIndex}"><b>CLASSIFICATION REQUIRED:</b> ${esc(x.message)}<span>CHOOSE CATEGORY ↓</span></button>`;
    return `<div class="issue ${x.severity}"><b>${x.severity==='error'?'ACTION REQUIRED':'NOTICE'}:</b> ${esc(x.message)}</div>`;
  }).join('')||'<div class="issue">✓ No issues found. The drawing list is ready to generate.</div>';
  document.querySelectorAll('[data-jump-rows]').forEach(button=>button.onclick=()=>jumpToDrawings(button.dataset.jumpRows));
  document.querySelectorAll('[data-jump-index]').forEach(button=>button.onclick=()=>jumpToRow(+button.dataset.jumpIndex));
}

function applyIssueStatuses(items){
  const duplicates=new Set(items.filter(x=>x.code==='DUPLICATE_DWG_NUMBER').flatMap(x=>x.scanIndices));
  const unconfirmed=new Set(items.filter(x=>x.code==='UNCONFIRMED_CLASSIFICATION').map(x=>Number(x.scanIndex)));
  for(const [i,row] of (scanData?.layouts??[]).entries()){
    const cell=$(`status-${i}`);if(!cell)continue;
    const duplicate=row.included&&duplicates.has(i),review=row.included&&unconfirmed.has(i);
    const messages=[...(review?['CONFIRM CATEGORY']:[]),...(duplicate?['DUPLICATE DRAWING NUMBER']:[]),...(row.warnings??[]).filter(code=>code!=='MULTIPLE_TITLE_BLOCKS')];
    cell.textContent=messages.length?messages.join(' · '):row.included?'READY':'未納入';cell.className=`status${duplicate||review?' error':messages.length?' warn':''}`;
  }
}

function jumpToDrawings(indices){
  const rows=indices.split(',').map(i=>$(`drawing-row-${i}`)).filter(Boolean);if(!rows.length)return;
  rows[0].scrollIntoView({behavior:'smooth',block:'center'});for(const row of rows)focusRow(row);
}
function jumpToRow(index){const row=$(`drawing-row-${index}`);if(!row)return;row.scrollIntoView({behavior:'smooth',block:'center'});focusRow(row);setTimeout(()=>row.querySelector('[data-category-index]')?.focus(),550)}
function focusRow(row){row.classList.remove('row-focus');void row.offsetWidth;row.classList.add('row-focus');setTimeout(()=>row.classList.remove('row-focus'),2400)}
function friendlyError(message,diagnosticId){return `Unable to analyze this DWG.\n\n${message}${diagnosticId?`\n\nDiagnostic ID:\n${diagnosticId}`:''}\n\nPlease send the Diagnostic ID to the administrator.`}
function busy(on,text){
  isBusy=on;$('scan').disabled=on||!preset;$('retryFailed').disabled=on||cadInputDirty||!canRetry();$('generate').disabled=on||hasBlockingIssues||cadInputDirty||!reviewedPlan;
  for(const id of ['saveCadInput','resetCadInput','blockNames','addDwg','reimport','dwg','dwgAdd','xlsx','batch','sheetSize','worksheet','refreshPreview','partialBatch','clearLocalData'])$(id).disabled=on;
  document.querySelectorAll('[data-attribute-tag],[data-cell],[data-formula],[data-include],[data-category-index],[data-confirm-category],[data-auto-category],[data-confirm-frames],[data-remove-file]').forEach(input=>input.disabled=on||input.hasAttribute('data-unavailable'));
  $('systemStatus').textContent=`● ${text}`;
}

async function request(url,options,diagnosticId){
  try{
    const r=await fetch(url,{...options,headers:{...sessionHeaders,...options.headers}}),data=await r.json();
    if(!r.ok){
      const details=(data.issues??[]).map(x=>x.message).join('\n');
      throw Object.assign(new Error(details||data.message||data.error),{status:r.status,code:data.error,sheets:data.sheets,diagnosticId:data.diagnosticId||diagnosticId});
    }
    return data;
  }catch(error){if(!error.diagnosticId)error.diagnosticId=diagnosticId;throw error}
}
function api(url,body){
  return request(url,body===undefined?{}:{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(body)});
}
function uploadDrawing(file,configId){
  const scanId=createScanId();
  return request('/api/scan-file',{method:'POST',headers:{'content-type':'application/octet-stream','X-Scan-Id':scanId,'X-Drawing-List-Name':encodeURIComponent(file.name),'X-Drawing-List-Config':configId},body:file},scanId);
}
function base64(file){return new Promise((resolve,reject)=>{const r=new FileReader();r.onload=()=>resolve(r.result.split(',')[1]);r.onerror=reject;r.readAsDataURL(file)})}
function updateDwgLabel(){$('dwgName').textContent=selectedDwgFiles.length?`${selectedDwgFiles.length} DWG FILES SELECTED`:'SELECT ONE OR MORE DRAWINGS'}
function createScanId(){const d=new Date(),p=n=>String(n).padStart(2,'0'),stamp=`${d.getFullYear()}${p(d.getMonth()+1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`,suffix=crypto.getRandomValues(new Uint16Array(1))[0].toString(16).padStart(4,'0').toUpperCase();return `${stamp}-${suffix}`}

$('openDiagnostics').onclick=async()=>{
  const button=$('openDiagnostics'),label=button.textContent;button.disabled=true;button.textContent='OPENING FOLDER…';
  try{const result=await api('/api/open-diagnostics',{});button.textContent='FOLDER OPENED ✓';button.title=result.path||''}catch(e){button.textContent='COULD NOT OPEN';alert(`Unable to open the diagnostic folder.\n\n${e.message}`)}finally{setTimeout(()=>{button.disabled=false;button.textContent=label},1800)}
};
$('clearLocalData').onclick=async()=>{
  const button=$('clearLocalData');button.disabled=true;
  try{
    const result=await api('/api/clear-local-data',{});
    $('clearDataStatus').textContent=`已清除 ${result.cacheFiles} 份快取與 ${result.logFiles} 份診斷紀錄。`;
  }catch(error){$('clearDataStatus').textContent=error.message}finally{button.disabled=isBusy}
};
const backToTop=$('backToTop');let scrollFrame=0;
function updateBackToTop(){scrollFrame=0;backToTop.classList.toggle('visible',window.scrollY>420)}
window.addEventListener('scroll',()=>{if(!scrollFrame)scrollFrame=requestAnimationFrame(updateBackToTop)},{passive:true});
backToTop.onclick=()=>window.scrollTo({top:0,behavior:'smooth'});updateBackToTop();
