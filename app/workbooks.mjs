import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {buildRegisterPreview} from './revision.mjs';

function clientError(status, message, code, sheets) {
  return Object.assign(new Error(message), {status, code, sheets});
}

function mappingKey(preset) {
  return JSON.stringify([preset.targetWorksheet, preset.outputFields.map(field => [field.name, field.startCell])]);
}

export function validateWorkbookMapping(preset, extension) {
  const invalid = message => {throw clientError(422, message, 'INVALID_MAPPING')};
  if (!preset || typeof preset.targetWorksheet !== 'string') invalid('Enter the target worksheet name.');
  if (!Array.isArray(preset.outputFields)) invalid('Configure the register output fields.');
  const maxRow = extension === '.xls' ? 65536 : 1048576;
  const maxColumn = extension === '.xls' ? 256 : 16384;
  const columns = new Map(), names = new Set();
  let firstRow;
  for (const field of preset.outputFields) {
    const name = field?.name;
    if (typeof name !== 'string' || !name.trim() || names.has(name)) invalid('Each output field must have a unique name.');
    names.add(name);
    const value = String(field.startCell ?? '').trim().toUpperCase();
    const match = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/.exec(value);
    if (!match) invalid(`${name}: invalid start cell "${value}". Enter a cell such as A9.`);
    const column = [...match[1]].reduce((n,letter) => 26*n + letter.charCodeAt(0)-64,0);
    const row = Number(match[2]);
    if (column > maxColumn || row > maxRow) invalid(`${name}: ${value} exceeds the ${extension} worksheet size.`);
    if (columns.has(column)) invalid(`${name} and ${columns.get(column)} both use column ${match[1]}.`);
    if (firstRow !== undefined && row !== firstRow) invalid(`${name}: ${value} must start on row ${firstRow} with the other output fields.`);
    columns.set(column,name);
    firstRow = row;
  }
  for (const required of ['Drawing Number','Drawing Title','Size','Current Batch']) {
    if (!names.has(required)) invalid(`Missing output field: ${required}.`);
  }
}

async function withTemplate(book, action) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'drawing-list-register-'));
  try {
    const template = path.join(dir, 'template' + book.extension);
    await fs.writeFile(template, book.bytes);
    return await action(template, dir);
  } finally {
    await fs.rm(dir, {recursive:true, force:true, maxRetries:3, retryDelay:100});
  }
}

// Book and preview handles belong to this running instance. Store only in memory;
// the same immutable template and write plan drive the download the user reviewed.
export function createWorkbookService(runWorker) {
  const books = new Map();
  const maxBooks = 8;
  const maxBookBytes = 128 * 1024 * 1024;

  async function workbookWorker(mode,template,config,output) {
    try {
      await runWorker(['-Mode',mode,'-Template',template,'-Plan',config,'-Output',output]);
    } catch (error) {
      const report = await fs.readFile(output+'.error.json','utf8').catch(()=>null);
      if (!report) throw error;
      const {code,message,sheets} = JSON.parse(report);
      throw clientError(422,message,code,sheets);
    }
  }

  async function open({templateFileName, templateBase64, preset}) {
    const extension = path.extname(String(templateFileName || '')).toLowerCase();
    if (!['.xls', '.xlsx'].includes(extension) || typeof templateBase64 !== 'string' || !templateBase64) {
      throw clientError(400, 'Select an XLS or XLSX workbook.');
    }
    validateWorkbookMapping(preset,extension);
    const book = {extension, bytes:Buffer.from(templateBase64, 'base64'), key:mappingKey(preset), plans:new Map()};
    book.history = await withTemplate(book, async (template, dir) => {
      const config = path.join(dir, 'config.json'), output = path.join(dir, 'register.json');
      await fs.writeFile(config, JSON.stringify({preset}));
      await workbookWorker('Inspect',template,config,output);
      return JSON.parse((await fs.readFile(output, 'utf8')).replace(/^\uFEFF/, ''));
    });
    let total = book.bytes.length;
    for (const cached of books.values()) total += cached.bytes.length;
    while (books.size && (books.size >= maxBooks || total > maxBookBytes)) {
      const oldest = books.keys().next().value;
      total -= books.get(oldest).bytes.length;
      books.delete(oldest);
    }
    const workbookId = crypto.randomUUID();
    books.set(workbookId, book);
    return {workbookId, worksheet:book.history.worksheet};
  }

  function getBook(id) {
    const book = books.get(id);
    if (!book) throw clientError(409, 'Workbook session expired. Refresh the Excel preview.');
    books.delete(id);
    books.set(id, book);
    return book;
  }

  function preview({workbookId, scan, preset}) {
    const book = getBook(workbookId);
    validateWorkbookMapping(preset,book.extension);
    if (book.key !== mappingKey(preset)) throw clientError(409, 'Worksheet mapping changed. Refresh the Excel preview.');
    const result = buildRegisterPreview(scan, preset, book.history);
    let previewId = null;
    if (!result.issues.some(issue => issue.severity === 'error')) {
      previewId = crypto.randomUUID();
      if (book.plans.size >= 4) book.plans.delete(book.plans.keys().next().value);
      book.plans.set(previewId, {
        preset, ...result.register, footerRow:book.history.footerRow, styleRow:book.history.styleRow,
        rows:result.rows.map(({kind,cells,sourceRow}) => ({kind,cells,...(sourceRow ? {sourceRow} : {})})),
      });
    }
    return {...result, previewId};
  }

  async function generate({workbookId, previewId}) {
    const book = getBook(workbookId), plan = book.plans.get(previewId);
    if (!plan) throw clientError(409, 'The reviewed Excel preview has expired. Refresh the preview before exporting.');
    return withTemplate(book, async (template, dir) => {
      const config = path.join(dir, 'plan.json'), output = path.join(dir, 'drawing-list' + book.extension);
      await fs.writeFile(config, JSON.stringify(plan));
      await workbookWorker('Write',template,config,output);
      const bytes = await fs.readFile(output);
      return {fileName:'Drawing List' + book.extension,
        mimeType:book.extension === '.xls' ? 'application/vnd.ms-excel' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        dataBase64:bytes.toString('base64')};
    });
  }

  return {open, preview, generate, release:id => books.delete(id)};
}
