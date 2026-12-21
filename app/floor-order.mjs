const collator = new Intl.Collator(undefined, {numeric:true, sensitivity:'base'});
const separator = /^[-_.\s/\\]+/;

export function drawingFloor(value) {
  const text = String(value ?? '').trim().toUpperCase();
  let match, rank, level, label;
  if ((match = /^(?:B(\d+)|BASE(?:MENT)?(?:[-_ ]?(\d+))?)(?=$|[-_.\s/\\])/.exec(text))) {
    rank = 0; level = -Number(match[1] ?? match[2] ?? 1); label = `B${Math.abs(level)}`;
  } else if ((match = /^(?:GF|GROUND(?:[-_ ]*FLOOR)?)(?=$|[-_.\s/\\])/.exec(text))) {
    rank = 1; level = 0; label = 'GF';
  } else if ((match = /^(?:RF|ROOF)(?=$|[-_.\s/\\])/.exec(text))) {
    rank = 4; level = 0; label = 'RF';
  } else if ((match = /^(?:(?:L|LEVEL|F|FLOOR)[-_ ]?(\d+)|(\d+)(?:F|FL)?)(?=$|[-_.\s/\\])/.exec(text))) {
    rank = 2; level = Number(match[1] ?? match[2]); label = `L${level}`;
  }
  if (!match || !Number.isSafeInteger(level)) return {rank:3, level:0, rest:text, canonical:text};
  const rest = text.slice(match[0].length).replace(separator, '');
  return {rank, level, rest, canonical:label + (rest ? `-${rest}` : '')};
}

export function normalizeFloorPrefix(value) { return drawingFloor(value).canonical; }

export function compareFloorNumbers(left, right) {
  const a = drawingFloor(left), b = drawingFloor(right);
  return a.rank - b.rank || a.level - b.level || collator.compare(a.rest, b.rest) || collator.compare(String(left), String(right));
}
