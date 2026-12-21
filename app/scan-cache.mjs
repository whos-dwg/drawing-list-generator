// Fields may depend on the date, other objects, or an external provider. A DWG
// byte hash alone cannot establish that a previously evaluated value is current.
export function canReuseScan(scan) {
  return scan?.status === 'ok' && scan.fieldEvaluation?.version === 1 &&
    scan.fieldEvaluation.fieldAttributeCount === 0 && scan.fieldEvaluation.failedAttributeCount === 0 &&
    Array.isArray(scan.layouts) && scan.layouts.every(layout =>
      !(layout.fieldErrors?.length) && !(layout.warnings ?? []).some(warning => warning.startsWith('FIELD_EVALUATION_FAILED:')));
}
