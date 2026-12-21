import test from 'node:test';
import assert from 'node:assert/strict';
import {defaultPreset,buildPreview} from '../core.mjs';
import {buildRegisterPreview} from '../revision.mjs';
import {scanBatch} from '../public/batch-scan.mjs';
import {canReuseScan} from '../scan-cache.mjs';

const layout = (number,title='LOOSE FURNITURE DETAIL') => ({
  layout:number,included:true,warnings:[],attributes:{DWG_NUMBER:number,DRAWING_TITLE_1:title}
});
const book = () => ({worksheet:'Drawing List', startRow:9, maxRows:65536,maxColumns:256,records:[]});
const scan = {layouts:[layout('L2-LF-201')]};

test('first issue leaves five spacers and marks Tender in the drawing column',()=>{
  const {register,rows} = buildRegisterPreview(scan,defaultPreset,book());
  assert.equal(rows.at(-1).cells.D10,'v');
  assert.equal(register.purpose.startRow,16);
  assert.equal(register.purpose.tenderRow,18);
  assert.equal(register.purpose.endRow,20);
  assert.equal(register.purpose.lines[2].D,'v');
});
test('prior DL and LF drawings move out of DETAILS and keep marks by number',()=>{
  const prior = {...book(),lastBatchColumn:'D',hasSavedLast:true,
    records:['L2-DL-001','L2-LF-201'].map((number,i)=>({row:i+10,number,title:'DETAIL',category:'DETAILS',size:'A1',history:{D:'v'}})),
    purpose:{lines:[{}, {}, {D:'v'}, {}, {}]}};
  const {register,rows}=buildRegisterPreview(scan,defaultPreset,prior);
  assert.deepEqual(register.counts,{new:0,reissued:1,retained:1});
  assert.equal(register.currentBatchColumn,'E');
  assert.deepEqual(register.purpose.lines[2],{D:'v',E:'v'});
  const drawings=rows.filter(row=>row.kind==='drawing');
  assert.deepEqual(drawings.map(r=>r.category),['LOOSE FURNITURE DETAIL','DECORATIVE LIGHTING DETAIL']);
  for(const r of drawings){
    assert.equal(r.cells['D'+(8+r.row)],'v');
    assert.equal(r.cells['E'+(8+r.row)],r.issueState==='retained'?'':'v');
  }
});
test('unmarked preview does not add a Tender mark',()=>{
  const {register}=buildRegisterPreview(scan,{...defaultPreset,issuedThisBatch:false},book());
  assert.equal(register.currentBatchColumn,null);
  assert.equal(register.purpose.lines[2].D,undefined);
});
test('a failed field clears stale data, blocks export and prevents cache reuse',()=>{
  const row={...layout('L2-LF-201'),fieldErrors:[{tag:'DWG_NUMBER'}]};
  const result=buildPreview({layouts:[row]},defaultPreset);
  assert.equal(result.layouts[0].attributes.DWG_NUMBER,'');
  assert.ok(result.issues.some(i=>i.code==='FIELD_EVALUATION_FAILED:DWG_NUMBER'&&i.severity==='error'));
  assert.equal(canReuseScan({status:'ok',layouts:[row],fieldEvaluation:{version:1,fieldAttributeCount:1,failedAttributeCount:1}}),false);
});
test('one failed DWG does not discard earlier or later results',async()=>{
  const result=await scanBatch(['first','bad','last'],async file=>{if(file==='bad')throw Error('bad DWG');return file});
  assert.deepEqual(result.successes.map(x=>x.file),['first','last']);
  assert.equal(result.failures[0].file,'bad');
});
