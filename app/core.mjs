import {cadInputFromPreset, mapCadAttributes, normalizeCadInput, sameBlockSelection} from './cad-input.mjs';
import {compareFloorNumbers, drawingFloor, normalizeFloorPrefix} from './floor-order.mjs';
import {completeFrames, frameGroups} from './public/batch-scan.mjs';

const CELL_RE = /^([A-Z]+)([1-9][0-9]*)$/i;
const TOKEN_RE = /\{([^{}]+)\}/g;

export function parseCell(cell) {
  const match = CELL_RE.exec(String(cell ?? '').trim());
  if (!match) throw new Error(`Invalid Excel start cell: ${cell}`);
  return { column: match[1].toUpperCase(), row: Number(match[2]) };
}

export function resolveToken(name, drawing) {
  const key = name.toUpperCase();
  if (key === 'LAYOUT_NAME') return drawing.layout ?? '';
  if (key === 'FILE_NAME') return drawing.fileName ?? '';
  if (key === 'SHEET_SIZE') return drawing.sheetSize ?? 'A1';
  if (key === 'ISSUED_THIS_BATCH') return drawing.issuedThisBatch ?? 'v';
  const attrs = drawing.attributes ?? {};
  const found = Object.keys(attrs).find(k => k.toUpperCase() === key);
  return found ? String(attrs[found] ?? '') : '';
}

export function normalizeScanResult(scan, input = {}) {
  const config = normalizeCadInput(input);
  for (const layout of scan?.layouts ?? []) {
    layout.rawAttributes = {...(layout.rawAttributes ?? layout.attributes)};
    // Older cached scans can contain the informational correction marker.
    layout.warnings = (layout.warnings ?? []).filter(warning => !warning.startsWith('LAYOUT_FIELD_RESOLVED:'));
    const failedTags = new Set((layout.fieldErrors ?? []).map(error => String(error.tag).toUpperCase()));
    for (const warning of layout.warnings) if (warning.startsWith('FIELD_EVALUATION_FAILED:')) failedTags.add(warning.slice('FIELD_EVALUATION_FAILED:'.length).toUpperCase());
    for (const tag of failedTags) {
      for (const key of Object.keys(layout.rawAttributes)) if (key.toUpperCase() === tag) layout.rawAttributes[key] = '';
      if (!layout.warnings.some(warning => warning.toUpperCase() === `FIELD_EVALUATION_FAILED:${tag}`)) layout.warnings.push(`FIELD_EVALUATION_FAILED:${tag}`);
    }
    layout.attributes = mapCadAttributes(layout.rawAttributes, config);
  }
  // Never infer a field value from repeated numbers or layout-name suffixes.
  // Literal values stay literal; native CAD evaluation supplies field values.
  return scan;
}

export function applyTransforms(value, transforms = []) {
  let result = String(value ?? '');
  for (const transform of transforms) {
    switch (transform.type) {
      case 'trim': result = result.trim(); break;
      case 'dedupeSpaces': result = result.replace(/\s+/g, ' '); break;
      case 'uppercaseEnglish': result = result.replace(/[a-z]+/g, s => s.toUpperCase()); break;
      case 'prefix': result = String(transform.value ?? '') + result; break;
      case 'suffix': result += String(transform.value ?? ''); break;
      case 'replace': result = result.split(String(transform.find ?? '')).join(String(transform.replace ?? '')); break;
      default: throw new Error(`Unknown transform: ${transform.type}`);
    }
  }
  return result;
}

export function renderFormula(formula, drawing, transforms = []) {
  const value = String(formula ?? '').replace(TOKEN_RE, (_, token) => resolveToken(token.trim(), drawing));
  return applyTransforms(value, transforms);
}

export function buildPreview(scan, preset) {
  scan = normalizeScanResult({...scan, layouts: (scan.layouts ?? []).map(layout => ({...layout}))}, cadInputFromPreset(preset));
  const allLayouts = (scan.layouts ?? []).map((x, scanIndex) => ({ ...x, scanIndex, fileName: x.fileName ?? scan.fileName, sheetSize:preset.sheetSize||'A1', issuedThisBatch:preset.issuedThisBatch===false?'':'v' }));
  const issues = validate(scan, preset);
  const classifications = allLayouts.map(drawing => ({scanIndex:drawing.scanIndex, ...classifyDrawingDetailed(drawing, preset)}));
  if (issues.some(item => item.code === 'INVALID_START_CELL' || item.code === 'OVERLAPPING_OUTPUT_COLUMNS')) {
    return {rows:[], issues, layouts:scan.layouts, classifications};
  }
  const source = allLayouts.filter(x => x.included);
  const organized = organizeDrawings(source, preset);
  const rows = [];
  let outputIndex = 0;
  const emptyCells = index => Object.fromEntries((preset.outputFields ?? []).map(field => { const start=parseCell(field.startCell); return [`${start.column}${start.row+index}`,'']; }));
  for (const item of organized) {
    if (item.kind === 'category') {
      const cells=emptyCells(outputIndex), titleField=(preset.outputFields??[]).find(x=>/title/i.test(x.name))??preset.outputFields?.[1]??preset.outputFields?.[0];
      if(titleField){const start=parseCell(titleField.startCell);cells[`${start.column}${start.row+outputIndex}`]=item.label;}
      rows.push({row:outputIndex+1,kind:'category',category:item.label,layout:'',cells});outputIndex++;continue;
    }
    if (item.kind === 'blank') { rows.push({row:outputIndex+1,kind:'blank',category:item.category,layout:'',cells:emptyCells(outputIndex)});outputIndex++;continue; }
    const drawing=item.drawing, index=outputIndex;
    const cells = {};
    for (const field of preset.outputFields ?? []) {
      const start = parseCell(field.startCell);
      cells[`${start.column}${start.row + index}`] = renderFormula(field.formula, drawing, field.transforms);
    }
    rows.push({ row:index+1,kind:'drawing',category:item.category,prefix:item.prefix,layout:drawing.layout,cells,drawing });outputIndex++;
  }
  return {
    rows,
    issues,
    layouts: scan.layouts,
    classifications
  };
}

export function drawingPrefix(drawing) {
  // Group rows by their actual drawing number. Layout names are only a
  // fallback because some consultants use unrelated layout labels.
  const value=String(resolveToken('DWG_NUMBER',drawing)||drawing.layout||'').trim().toUpperCase();
  return value.replace(/(^|[-_. ])(LF|DL)(?=\d)/g,'$1$2-').replace(/(?:[-_. ]\d+[A-Z]?)+$/i,'').replace(/[-_. ]+$/,'')||value;
}

export function classifyDrawing(drawing, preset) {
  return classifyDrawingDetailed(drawing, preset).category;
}

function normalizeTitleWords(value) {
  return String(value ?? '').normalize('NFKC').toUpperCase()
    .replace(/[^\p{L}\p{N}]+/gu, ' ').trim()
    .replace(/\b(PLANS|ELEVATIONS|DETAILS|SECTIONS|SCHEDULES)\b/g, word => word.slice(0,-1));
}

function drawingTitle(drawing) {
  return normalizeTitleWords(['DRAWING_TITLE_1','DRAWING_TITLE_2','DRAWING_TITLE_3','DRAWING_TITLE_4']
    .map(tag => resolveToken(tag,drawing)).join(' '));
}

const specialtyDetails = new Set(['LOOSE FURNITURE DETAIL','DECORATIVE LIGHTING DETAIL']);

function classifyTitle(title, rules) {
  const matches = new Map();
  for (const rule of rules) {
    const keyword = (rule.keywords ?? []).find(value => {
      const phrase = normalizeTitleWords(value);
      if (!phrase) return false;
      // Punctuation was normalized above; only English words need boundaries.
      const start = /^[A-Z0-9]/.test(phrase) ? '\\b' : '';
      const end = /[A-Z0-9]$/.test(phrase) ? '\\b' : '';
      return new RegExp(start + phrase + end, 'u').test(title);
    });
    if (keyword) matches.set(rule.name, keyword);
  }
  // A specific detail label includes the general word DETAIL.
  if (matches.has('DOOR DETAIL') || matches.has('MILLWORK DETAIL') ||
      [...matches.keys()].some(name => specialtyDetails.has(name))) matches.delete('DETAILS');
  return matches;
}

export function classifyDrawingDetailed(drawing, preset) {
  const fallback=preset.defaultCategory||'OTHER DRAWINGS';
  const allowed=new Set([...(preset.classificationOrder??[]),fallback]);
  const manual=String(drawing.categoryOverride??'').trim();
  if(manual&&allowed.has(manual))return {category:manual,confidence:'manual',needsConfirmation:false,manual:true,titleCategory:'',numberCategory:'',numberToken:'',reason:`Manually assigned to ${manual}.`};

  const titleMatches=classifyTitle(drawingTitle(drawing),preset.classificationRules??[]);
  const number=String(resolveToken('DWG_NUMBER',drawing)||drawing.layout||'').trim().toUpperCase();
  const numberEvidence=classifyDrawingNumber(number,preset);
  const numberCategory=numberEvidence.categories.join(' / ');

  // A generic DETAILS label does not contradict an LF or DL number.
  if (specialtyDetails.has(numberCategory)) titleMatches.delete('DETAILS');
  const titleCategory=[...titleMatches.keys()].join(' / ');
  if (numberEvidence.categories.length>1 || titleMatches.size>1) {
    const conflicts=[];
    if (numberEvidence.categories.length>1) conflicts.push(`Drawing-number codes ${numberEvidence.token} match ${numberCategory}.`);
    if (titleMatches.size>1) conflicts.push(`Drawing title matches ${titleCategory}.`);
    return {category:fallback,confidence:'low',needsConfirmation:true,manual:false,titleCategory,numberCategory,numberToken:numberEvidence.token,reason:conflicts.join(' ')};
  }
  if(titleCategory&&numberCategory&&titleCategory===numberCategory)return {category:titleCategory,confidence:'high',needsConfirmation:false,manual:false,titleCategory,numberCategory,numberToken:numberEvidence.token,reason:`Title and drawing-number code ${numberEvidence.token} agree.`};
  if(titleCategory&&numberCategory&&titleCategory!==numberCategory)return {category:fallback,confidence:'low',needsConfirmation:true,manual:false,titleCategory,numberCategory,numberToken:numberEvidence.token,reason:`Title suggests ${titleCategory}, but code ${numberEvidence.token} suggests ${numberCategory}.`};
  if(titleCategory)return {category:titleCategory,confidence:'medium',needsConfirmation:false,manual:false,titleCategory,numberCategory:'',numberToken:'',reason:`Classified from drawing title (${titleMatches.get(titleCategory)}).`};
  if(numberCategory)return {category:numberCategory,confidence:'medium',needsConfirmation:false,manual:false,titleCategory:'',numberCategory,numberToken:numberEvidence.token,reason:`Classified from drawing-number code ${numberEvidence.token}.`};
  return {category:fallback,confidence:'low',needsConfirmation:drawing.categoryConfirmed!==true,manual:false,titleCategory:'',numberCategory:'',numberToken:'',reason:'No recognized drawing-type code or title keyword was found.'};
}

function classifyDrawingNumber(number,preset){
  // A drawing number such as L2-A-P1-001 is intentionally read segment by
  // segment. This makes the middle "drawing type" useful without assuming
  // that every company uses the same floor or discipline prefix.
  const tokens=String(number??'').toUpperCase().split(/[-_.\s/\\]+/).map(x=>x.trim()).filter(Boolean);
  const rules=preset.numberClassificationRules??defaultNumberClassificationRules;
  const matches=[];
  for(const token of tokens){
    for(const rule of rules){
      if((rule.codes??[]).some(code=>codeMatches(token,String(code).toUpperCase())))matches.push({category:rule.name,token});
    }
  }
  const categories=[...new Set(matches.map(x=>x.category))];
  return {categories,token:[...new Set(matches.map(x=>x.token))].join('/')};
}

// Older lists filed these codes under DETAILS or OTHER DRAWINGS.
// Keep explicit, more specific archived categories and current manual choices.
export function historicalCategory(number,category,preset){
  if (category && !['DETAILS',preset.defaultCategory,'OTHER DRAWINGS'].includes(category)) return category;
  const {categories}=classifyDrawingNumber(number,preset);
  return categories.length===1 && specialtyDetails.has(categories[0]) ? categories[0] : category;
}

function codeMatches(token,code){
  if ((code==='LF'||code==='DL') && token.startsWith(code) && /^\d+[A-Z]?$/.test(token.slice(2))) return true;
  if(code==='P#')return /^P\d+[A-Z]?$/.test(token);
  return token===code;
}

export function organizeDrawings(drawings,preset){
  if(!preset.autoClassify) return drawings.map(drawing=>({kind:'drawing',drawing,category:'',prefix:drawingPrefix(drawing)}));
  const order=preset.classificationOrder??(preset.classificationRules??[]).map(x=>x.name), groups=new Map();
  for(const drawing of drawings){const category=classifyDrawingDetailed(drawing,preset).category;if(!groups.has(category))groups.set(category,[]);groups.get(category).push(drawing);}
  const names=[...order.filter(x=>groups.has(x)),...groups.keys()].filter((x,i,a)=>a.indexOf(x)===i),result=[];
  for(const [categoryIndex,category] of names.entries()){
    if(categoryIndex)result.push({kind:'blank',category:names[categoryIndex-1]});
    result.push({kind:'category',label:category});
    const subgroups=new Map();
    for(const drawing of groups.get(category)){const rawPrefix=normalizeFloorPrefix(category==='MILLWORK DETAIL'?'MILLWORK':drawingPrefix(drawing)),prefix=category==='DETAILS'?normalizeDetailPrefix(rawPrefix):rawPrefix;if(!subgroups.has(prefix))subgroups.set(prefix,[]);subgroups.get(prefix).push(drawing);}
    const subgroupEntries=[...subgroups.entries()];
    if(category==='PLANS & ELEVATIONS')subgroupEntries.sort((a,b)=>planElevationRank(a[1])-planElevationRank(b[1])||compareFloorNumbers(planFloorPrefix(a[0]),planFloorPrefix(b[0]))||compareFloorNumbers(a[0],b[0]));
    if(category==='DETAILS')subgroupEntries.sort((a,b)=>compareDetailSubgroups(a[0],b[0]));
    if(category!=='PLANS & ELEVATIONS'&&category!=='DETAILS')subgroupEntries.sort((a,b)=>compareFloorNumbers(a[0],b[0]));
    let subgroupIndex=0,previousSection=null;
    for(const [prefix,items] of subgroupEntries){
      const section=subgroupSection(category,prefix,items);
      if(subgroupIndex++&&preset.blankRowOnPrefixChange!==false&&section!==previousSection)result.push({kind:'blank',category});
      previousSection=section;
      items.sort((a,b)=>compareFloorNumbers(category==='DETAILS'?normalizeDetailPrefix(resolveToken('DWG_NUMBER',a)||a.layout):(resolveToken('DWG_NUMBER',a)||a.layout),category==='DETAILS'?normalizeDetailPrefix(resolveToken('DWG_NUMBER',b)||b.layout):(resolveToken('DWG_NUMBER',b)||b.layout)));
      for(const drawing of items)result.push({kind:'drawing',drawing,category,prefix:drawingPrefix(drawing)});
    }
  }
  return result;
}

function subgroupSection(category,prefix,items){
  if(category==='PLANS & ELEVATIONS')return `${planElevationRank(items)}|${planFloorPrefix(prefix)}`;
  if(category==='DETAILS')return detailSpaceRank(prefix)===0?`0|${detailPrefixRank(prefix)}`:`1|${detailSpacePrefix(prefix)}|${detailPrefixRank(prefix)}`;
  if(category==='MILLWORK DETAIL')return 'MILLWORK';
  return prefix;
}

function planElevationRank(drawings){
  const title=drawings.map(drawingTitle).join(' ');
  if(/\bPLAN\b/.test(title)||drawings.some(drawing=>/(?:^|[-_. ])P\d+(?:[-_. ]|$)/i.test(resolveToken('DWG_NUMBER',drawing)||drawing.layout)))return 0;
  if(/\bELEVATION\b/.test(title)||drawings.some(drawing=>/(?:^|[-_. ])(?:EL|ELE|ELEV|EV)(?:[-_. ]|$)/i.test(resolveToken('DWG_NUMBER',drawing)||drawing.layout)))return 1;
  return 2;
}

function planFloorPrefix(prefix){
  const value=String(prefix??'').toUpperCase();
  const match=/^(.*?)[-_](?:P\d+|EL|ELE|ELEV|EV)(?:-|$)/.exec(`${value}-`);
  const floorPart=match?.[1]??'';
  if(!floorPart)return '';
  const parsed=drawingFloor(floorPart);
  return parsed.rank===3?'':parsed.canonical.split('-')[0];
}

function detailPrefixRank(prefix){
  const value=String(prefix??'').toUpperCase();
  if(value==='DC'||value.endsWith('-DC'))return 0;
  if(value==='DW'||value.endsWith('-DW'))return 1;
  if(value==='DF'||value.endsWith('-DF'))return 2;
  return 3;
}

function detailSpacePrefix(prefix){
  const value=String(prefix??'').toUpperCase();
  const space=value.replace(/-(?:DC|DW|DF)$/,'').replace(/^(?:DC|DW|DF)$/,'');
  return space==='TPY'?'TYP':space;
}

function detailSpaceRank(prefix){
  const space=detailSpacePrefix(prefix);
  if(!space)return 0;
  if(space==='TYP')return 1;
  return 2;
}

function compareDetailSubgroups(a,b){
  const ra=detailSpaceRank(a),rb=detailSpaceRank(b);
  if(ra!==rb)return ra-rb;
  if(ra===0)return detailPrefixRank(a)-detailPrefixRank(b)||compareFloorNumbers(a,b);
  return compareFloorNumbers(detailSpacePrefix(a),detailSpacePrefix(b))||detailPrefixRank(a)-detailPrefixRank(b)||compareFloorNumbers(a,b);
}

function normalizeDetailPrefix(value){return String(value??'').toUpperCase().replace(/^TPY-/,'TYP-')}

export function validate(scan, preset) {
  const issues = [];
  if (scan.batchReview?.failedFiles?.length && scan.batchReview.confirmed !== true) {
    issues.push(issue('error', 'PARTIAL_BATCH_UNCONFIRMED', '請重試失敗的 DWG，或確認本次略過失敗檔案。'));
  }
  for (const indices of frameGroups(scan.layouts ?? []).values()) {
    const frames = indices.map(i => scan.layouts[i]);
    const label = [frames[0].fileName ?? scan.fileName, frames[0].layout].filter(Boolean).join(' / ');
    if (!completeFrames(frames) && frames.some(row => row.included)) {
      issues.push(issue('error', 'INCOMPLETE_FRAME_CANDIDATES', label + '：請使用支援逐圖框掃描的版本重新掃描，或排除此配置。', label, {scanIndices:indices}));
    } else if (!frames.every(row => row.frameSelectionConfirmed === true)) {
      issues.push(issue('error', 'UNCONFIRMED_TITLE_BLOCKS', label + '：請確認本次要採用哪些圖框。', label, {scanIndices:indices}));
    }
  }
  if (!(scan.layouts ?? []).some(layout => layout.included)) issues.push(issue('error', 'NO_SELECTED_DRAWINGS', 'No drawings are selected. Check the block names in Admin, scan again, and select the drawing rows to export.'));
  if (scan.cadInput && !sameBlockSelection(scan.cadInput, cadInputFromPreset(preset))) return [issue('error', 'SCAN_BLOCK_CONFIG_CHANGED', 'Block selection changed. Scan the drawings again to read the selected blocks.')];
  if (!preset.targetWorksheet?.trim()) issues.push(issue('error', 'MISSING_WORKSHEET', 'Target worksheet is required.'));
  const usedColumns = new Map();
  for (const field of preset.outputFields ?? []) {
    try {
      const {column} = parseCell(field.startCell);
      if (usedColumns.has(column)) issues.push(issue('error','OVERLAPPING_OUTPUT_COLUMNS',`Use separate columns for ${usedColumns.get(column)} and ${field.name}. Both are mapped to ${column}.`,field.name));
      usedColumns.set(column,field.name);
    } catch (e) { issues.push(issue('error', 'INVALID_START_CELL', e.message, field.name)); }
  }
  const numberField = (preset.outputFields ?? []).find(field => field.name === 'Drawing Number');
  const numbers = new Map();
  for (const [scanIndex,layout] of (scan.layouts ?? []).entries()) {
    for (const warning of layout.warnings ?? []) {
      // Empty optional title-block attributes remain visible in the row STATUS,
      // but do not flood the actionable review list one attribute at a time.
      if (warning.startsWith('EMPTY_ATTRIBUTE:') || warning === 'MULTIPLE_TITLE_BLOCKS') continue;
      issues.push(issue(layout.included&&(warning.startsWith('MISSING_')||warning.startsWith('FIELD_EVALUATION_FAILED:')) ? 'error' : 'warning', warning, `${layout.fileName?layout.fileName+' / ':''}${layout.layout}: ${warning}`, layout.layout));
    }
    if (!layout.included) continue;
    const classification=classifyDrawingDetailed(layout,preset);
    if(classification.needsConfirmation)issues.push(issue('error','UNCONFIRMED_CLASSIFICATION',`${layout.fileName?layout.fileName+' / ':''}${layout.layout}: confirm a category before generating. ${classification.reason}`,layout.layout,{scanIndex}));
    const sourceNumber = resolveToken('DWG_NUMBER', layout).trim();
    if (!sourceNumber) issues.push(issue('error', 'MISSING_DWG_NUMBER', `${layout.layout}: missing DWG_NUMBER`, layout.layout));
    const no = numberField ? renderFormula(numberField.formula, {...layout, fileName:layout.fileName ?? scan.fileName, sheetSize:preset.sheetSize || 'A1', issuedThisBatch:preset.issuedThisBatch===false?'':'v'}, numberField.transforms).trim() : sourceNumber;
    if (sourceNumber && !no) issues.push(issue('error','EMPTY_OUTPUT_DRAWING_NUMBER',`${layout.fileName ?? scan.fileName ?? 'DWG'} / ${layout.layout}: the Drawing Number formula produced an empty identifier. Check the output formula.`,layout.layout));
    if (no) {
      const key=no.toUpperCase(), source=[layout.fileName??scan.fileName??'Unknown DWG',layout.layout,layout.frameId ? '圖框 '+layout.frameId : ''].filter(Boolean).join(' / ');
      if(!numbers.has(key))numbers.set(key,[]);
      numbers.get(key).push({source,scanIndex});
    }
    const title = ['DRAWING_TITLE_1','DRAWING_TITLE_2','DRAWING_TITLE_3','DRAWING_TITLE_4'].map(k => resolveToken(k, layout)).join('').trim();
    if (!title) issues.push(issue('warning', 'MISSING_DRAWING_TITLE', `${layout.layout}: drawing title is empty`, layout.layout));
  }
  for (const [number, entries] of numbers) {
    if(entries.length>1)issues.push(issue('error','DUPLICATE_DWG_NUMBER',`Duplicate drawing number ${number} — ${entries.length} selected entries.`,number,{
      sources:entries.map(entry=>entry.source),scanIndices:entries.map(entry=>entry.scanIndex)
    }));
  }
  return issues;
}

const issue = (severity, code, message, context = '', details = {}) => ({ severity, code, message, context, ...details });

export const defaultPreset = {
  name: 'HBA Drawing List', titleBlockName: 'A1_TITLE_EN', targetWorksheet: 'Drawing List', sheetSize:'A1', sortMethod: 'layoutOrder', autoClassify:true, blankRowOnPrefixChange:true, defaultCategory:'OTHER DRAWINGS', classificationOrder:['PLANS & ELEVATIONS','DETAILS','DOOR SCHEDULE','DOOR DETAIL','MILLWORK DETAIL','LOOSE FURNITURE DETAIL','DECORATIVE LIGHTING DETAIL','OTHER DRAWINGS'],
  cadInput: normalizeCadInput(),
  classificationRules:[
    {name:'DOOR SCHEDULE',keywords:['DOOR SCHEDULE']},
    {name:'DOOR DETAIL',keywords:['DOOR DETAIL']},
    {name:'MILLWORK DETAIL',keywords:['MILLWORK','JOINERY']},
    {name:'LOOSE FURNITURE DETAIL',keywords:['LOOSE FURNITURE DETAIL']},
    {name:'DECORATIVE LIGHTING DETAIL',keywords:['DECORATIVE LIGHTING DETAIL']},
    {name:'PLANS & ELEVATIONS',keywords:['PLAN','ELEVATION']},
    {name:'DETAILS',keywords:['DETAIL','SECTION']}
  ],
  numberClassificationRules:[
    {name:'PLANS & ELEVATIONS',codes:['P#','EL','ELE','ELEV','EV']},
    {name:'DETAILS',codes:['DC','DW','DF']},
    {name:'DOOR SCHEDULE',codes:['DS']},
    {name:'DOOR DETAIL',codes:['DD']},
    {name:'MILLWORK DETAIL',codes:['DM','MW','JN']},
    {name:'LOOSE FURNITURE DETAIL',codes:['LF']},
    {name:'DECORATIVE LIGHTING DETAIL',codes:['DL']}
  ],
  outputFields: [
    { name: 'Drawing Number', startCell: 'A9', formula: '{DWG_NUMBER}', transforms: [{ type: 'trim' }] },
    { name: 'Drawing Title', startCell: 'B9', formula: '{DRAWING_TITLE_1} {DRAWING_TITLE_3} {DRAWING_TITLE_2} {DRAWING_TITLE_4}', transforms: [{ type: 'trim' }, { type: 'dedupeSpaces' }, { type: 'uppercaseEnglish' }, { type: 'replace', find: 'ELEVATIONS', replace: 'ELEVATION' }] },
    { name: 'Size', startCell: 'C9', formula: '{SHEET_SIZE}', transforms: [{ type: 'trim' }, { type: 'uppercaseEnglish' }] },
    { name: 'Current Batch', startCell: 'D9', formula: '{ISSUED_THIS_BATCH}', transforms: [{ type: 'trim' }] }
  ]
};

const defaultNumberClassificationRules=defaultPreset.numberClassificationRules;
