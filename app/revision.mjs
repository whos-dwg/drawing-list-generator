import {buildPreview, historicalCategory, organizeDrawings, parseCell} from './core.mjs';

const roles = {number:'Drawing Number', title:'Drawing Title', size:'Size', batch:'Current Batch'};
const drawingKey = value => String(value ?? '').trim().toUpperCase();
const problem = (code, message) => ({severity:'error', code, message});

function columnIndex(column) {
  if (!/^[A-Z]{1,3}$/.test(column)) return Infinity;
  return [...column].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
}

function columnName(index) {
  let column = '';
  for (; index > 0; index = Math.floor((index - 1) / 26)) {
    column = String.fromCharCode(65 + (index - 1) % 26) + column;
  }
  return column;
}

function registerMapping(preset, workbook, issues) {
  const fields = (preset.outputFields ?? []).map(field => ({...field, ...parseCell(field.startCell)}));
  const columns = {};
  for (const [role, name] of Object.entries(roles)) {
    const matches = fields.filter(field => field.name === name);
    if (matches.length !== 1) {
      issues.push(problem('MISSING_REGISTER_FIELD',`Configure exactly one "${name}" field for the drawing register.`));
      return;
    }
    columns[role] = matches[0].column;
  }
  const startRow = fields[0].row;
  if (fields.some(field => field.row !== startRow)) {
    issues.push(problem('MISALIGNED_REGISTER_FIELDS','Map every register field to the same start row so the drawing number, title, size and issue marks stay together.'));
    return;
  }
  if (workbook.startRow !== startRow) {
    issues.push(problem('WORKBOOK_MAPPING_CHANGED','The workbook was inspected with a different start row. Rebuild the preview for these settings.'));
    return;
  }
  if (startRow > workbook.maxRows || fields.some(field => columnIndex(field.column) > workbook.maxColumns)) {
    issues.push(problem('REGISTER_OUT_OF_BOUNDS','A mapped start cell exceeds the row or column limit of the selected workbook.'));
    return;
  }
  return {fields, columns, startRow};
}

function issueColumns(workbook, mapping, preset, issues) {
  const {fields, columns} = mapping;
  const reserved = new Set(fields.filter(field => field.column !== columns.batch).map(field => field.column));
  const first = columnIndex(columns.batch);
  let last = workbook.lastBatchColumn ? columnIndex(workbook.lastBatchColumn) : 0;
  // Legacy lists with drawing rows and no readable marks or dated header can
  // still represent an intentionally unmarked first issue.
  if (workbook.records.length && !workbook.hasSavedLast) last = Math.max(first, last);
  for (const record of workbook.records) {
    for (const column of Object.keys(record.history ?? {})) {
      const index = columnIndex(column);
      if (index < first || index > workbook.maxColumns || reserved.has(column)) {
        issues.push(problem('BATCH_MAPPING_CONFLICT',`Historical marks for "${record.number}" in column ${column} conflict with the configured output columns. Check the mapping against the previous issue.`));
        return;
      }
      last = Math.max(last, index);
    }
  }
  if (preset.issuedThisBatch === false) {
    const batchColumns = [];
    const end = Math.max(first, last);
    for (let index = first; index <= end; index++) {
      const column = columnName(index);
      if (!reserved.has(column)) batchColumns.push(column);
    }
    return {batchColumns, currentBatchColumn:null, lastBatchColumn:last ? columnName(last) : null};
  }
  let next = Math.max(first, last + 1);
  while (next <= workbook.maxColumns && reserved.has(columnName(next))) next++;
  if (next > workbook.maxColumns) {
    issues.push(problem('NO_FREE_BATCH_COLUMN','The workbook has no available column after the last recorded issue. Use a workbook format with more columns or archive this register.'));
    return;
  }
  const batchColumns = [];
  for (let index = first; index <= next; index++) {
    const column = columnName(index);
    if (!reserved.has(column)) batchColumns.push(column);
  }
  const current = columnName(next);
  return {batchColumns, currentBatchColumn:current, lastBatchColumn:current};
}

function mergeRecords(workbook, preview, mapping, preset, currentBatchColumn) {
  const {fields, columns, startRow} = mapping;
  const records = new Map();
  const counts = {new:0, reissued:0, retained:0};
  for (const record of workbook.records) {
    const key = drawingKey(record.number);
    if (!key || records.has(key)) {
      const earlier = records.get(key);
      const message = earlier
        ? `Previous worksheet "${workbook.worksheet}" has duplicate drawing number "${record.number}" on rows ${earlier.originalRow} and ${record.row}. Resolve the duplicate in a copy before updating.`
        : `Previous worksheet "${workbook.worksheet}" has no drawing number on register row ${record.row}. Check that row before updating.`;
      preview.issues.push(problem('AMBIGUOUS_HISTORICAL_NUMBER',message));
      continue;
    }
    const cells = {...record.extraCells, [columns.number]:record.number, [columns.title]:record.title, [columns.size]:record.size, ...record.history};
    records.set(key, {originalRow:record.row, layout:String(record.number), category:historicalCategory(record.number,record.category,preset), issueState:'retained', cells});
    counts.retained++;
  }

  for (const row of preview.rows) {
    if (row.kind !== 'drawing') continue;
    const actualRow = startRow + row.row - 1;
    const cells = Object.fromEntries(fields.map(field => [field.column,row.cells[field.column + actualRow]]));
    const key = drawingKey(cells[columns.number]);
    const previous = records.get(key);
    const mark = preset.issuedThisBatch === false ? '' : cells[columns.batch];
    delete cells[columns.batch];
    // Keep the spelling originally used as the history key on a case-only reissue.
    if (previous) cells[columns.number] = previous.cells[columns.number];
    const issueState = previous ? 'reissued' : 'new';
    counts[issueState]++;
    if (previous) counts.retained--;
    records.set(key, {
      layout:row.layout, category:row.category, issueState,
      ...(previous?.originalRow ? {originalRow:previous.originalRow} : {}),
      cells:{...previous?.cells, ...cells, ...(currentBatchColumn ? {[currentBatchColumn]:mark} : {})}
    });
  }
  return {records,counts};
}

// Keep the legend separate from register rows so it cannot affect counts or sort order.
function planPurpose(workbook, mapping, batches, end) {
  const {number, title} = mapping.columns;
  const source = workbook.purpose;
  const template = source?.lines ?? [
    {[number]:'Purpose of Issue 發圖目的'},
    {[number]:' P I Cr I Pr ',[title]:' Preliminary I Comment I Presentation 初步資料 I 給予意見 I 概念介紹'},
    {[number]:' T',[title]:' Tender 投標'},
    {[number]:' Con',[title]:' Construction 施工'},
    {[number]:' I I O',[title]:' Information I Other 參考資料 I 其他'}
  ];
  const lines = template.map(line => ({...line}));
  if (batches.currentBatchColumn) lines[2][batches.currentBatchColumn] = 'v';
  // Preserve pre-existing standalone notes if they precede the legend.
  const shift = workbook.footerRow ? Math.max(0, end - workbook.footerRow + 1) : 0;
  const previousContent = workbook.otherFooterEnd ? workbook.otherFooterEnd + shift : end;
  const startRow = Math.max(end, previousContent) + 6;
  const printColumn = columnName(Math.min(workbook.maxColumns,Math.max(
    workbook.printRight || 12, ...mapping.fields.map(f=>columnIndex(f.column)),
    columnIndex(batches.lastBatchColumn || mapping.columns.batch))));
  return {sourceRow:source?.sourceRow ?? null, startRow, endRow:startRow+4,
    tenderRow:startRow+2, printColumn, lines};
}

// Inspect the workbook once, then plan every register cell in JavaScript. The
// writer consumes these exact addresses; it does not sort or merge a second time.
export function buildRegisterPreview(scan, preset, workbook) {
  const preview = buildPreview(scan, preset);
  const blocked = () => ({...preview,rows:[],register:null});
  if (preview.issues.some(issue => issue.severity === 'error')) return blocked();
  const mapping = registerMapping(preset, workbook, preview.issues);
  if (!mapping) return blocked();
  const batches = issueColumns(workbook, mapping, preset, preview.issues);
  if (!batches) return blocked();
  const {columns, fields, startRow} = mapping;
  const {currentBatchColumn, lastBatchColumn, batchColumns} = batches;
  const {records,counts} = mergeRecords(workbook, preview, mapping, preset, currentBatchColumn);
  if (preview.issues.some(issue => issue.severity === 'error')) return blocked();

  const drawings = [...records.values()].map(record => ({
    layout:record.layout, categoryOverride:record.category, record,
    attributes:{DWG_NUMBER:record.cells[columns.number], DRAWING_TITLE_1:record.cells[columns.title]}
  }));
  const ordered = organizeDrawings(drawings,preset);
  if (startRow + ordered.length - 1 > workbook.maxRows) {
    preview.issues.push(problem('REGISTER_OUT_OF_BOUNDS','The merged list exceeds the worksheet row limit. Select a workbook format with more rows.'));
    return blocked();
  }
  const managed = [...new Set([...fields.map(field=>field.column), ...batchColumns])].sort((a,b)=>columnIndex(a)-columnIndex(b));
  const rows = ordered.map((item,index) => {
    const actualRow = startRow + index;
    const record = item.drawing?.record;
    const values = record?.cells ?? (item.kind === 'category' ? {[columns.title]:item.label} : {});
    const cells = Object.fromEntries(managed.map(column=>[column + actualRow,String(values[column] ?? '')]));
    return {row:index+1,kind:item.kind,category:item.label ?? item.category,layout:record?.layout ?? '',
      ...(record ? {issueState:record.issueState} : {}),...(record?.originalRow ? {sourceRow:record.originalRow} : {}),cells};
  });
  const purpose = planPurpose(workbook,mapping,batches,startRow+ordered.length-1);
  if (purpose.endRow > workbook.maxRows) {
    preview.issues.push(problem('REGISTER_OUT_OF_BOUNDS','The register needs five blank rows and five Purpose of Issue rows after the final entry.'));
    return blocked();
  }
  const register = {purpose, worksheet:workbook.worksheet, startRow, existingEndRow:workbook.endRow,
    footerRow:workbook.footerRow ?? null, categoryRows:workbook.categoryRows ?? [], columns, batchColumns, currentBatchColumn, lastBatchColumn, counts};
  return {...preview,rows,register};
}
