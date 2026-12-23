export const movingReads: ReadonlySet<string> = new Set([
  'OFFSET',
  'INDIRECT',
  'GETPIVOTDATA',
  'CUBEVALUE',
  'CUBEMEMBER',
])
export const changesWithTime: ReadonlySet<string> = new Set(['RTD', 'CALL', 'REGISTER.ID'])
