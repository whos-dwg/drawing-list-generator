// Keep Core Console work sequential and isolate each file's failure. A bad DWG
// must not discard completed scans or prevent later files from being read.
export async function scanBatch(files, worker, onProgress = () => {}) {
  const successes = [], failures = [];
  for (const [index, file] of files.entries()) {
    try { successes.push({file, result: await worker(file, index)}); }
    catch (error) { failures.push({file, error}); }
    onProgress({completed:index + 1,total:files.length,succeeded:successes.length,failed:failures.length});
  }
  return {successes, failures};
}

export const maxDrawingBytes = 512 * 1024 * 1024;

export function mergeFiles(current, added) {
  // A File does not expose its absolute path. Distinct selections must survive
  // even when files in different folders share a name, length and timestamp.
  return [...new Set([...current, ...added])];
}

export function layoutKey(row) {
  return JSON.stringify([row.sourceKey ?? row.fileName ?? '', row.layoutIndex ?? '', row.layout]);
}

export function frameGroups(layouts) {
  const groups = new Map();
  for (const [index, row] of layouts.entries()) {
    if (!(row.titleBlockCount > 1 || row.warnings?.includes('MULTIPLE_TITLE_BLOCKS'))) continue;
    const key = layoutKey(row);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(index);
  }
  return groups;
}

export function completeFrames(rows) {
  const ids = new Set(rows.map(row => row.frameId));
  return rows.every(row => row.frameId && row.titleBlockCount === rows.length) && ids.size === rows.length;
}
