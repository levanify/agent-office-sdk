import { callsWith, choices } from './choices.mjs'
export const calls = (random) => {
  const each = (name) => choices.value.map((value) => `${name}(${value})`)
  const all = Object.fromEntries(['ISBLANK', 'ISERR', 'ISNA', 'ISTEXT', 'ISNONTEXT', 'ISLOGICAL', 'ISREF', 'N', 'T', 'TYPE', 'ERROR.TYPE'].map((name) => [name, each(name)]))
  return {
    ...all, ISREF: [...all.ISREF, 'ISREF(S1:S3)', 'ISREF(INDIRECT("S1"))', 'ISREF(OFFSET(S1,1,0))'], N: [...all.N, 'N(S3:S5)', 'N("2024-01-01")'], T: [...all.T, 'T(U1:U3)', 'T(S1:S3)'], TYPE: [...all.TYPE, 'TYPE({1,2})', 'TYPE(S1:S3)'],
    ISEVEN: callsWith(random, 'ISEVEN', ['number']), ISODD: callsWith(random, 'ISODD', ['number']), ISFORMULA: ['T6', 'T1', 'S50', 'D1', 'C11', 'U1', 'D2', 'D3', 'T10', 'A1', 'C1', 'T4'].map((cell) => `ISFORMULA(${cell})`), NA: ['NA()', 'ISNA(NA())', 'IFERROR(NA(),3)'],
  }
}
