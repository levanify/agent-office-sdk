import { seededNumbers } from '@office/draw'
import { expect, it } from 'vitest'
import { plainNumber, renameCalls, signedNumber } from './ods-words.ts'

const before = {
  plain: /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/,
  signed: /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/,
  called: /([A-Za-z_][\w.]*)(?=\s*\()/g,
}
const known = (name: string): string | undefined => (name.includes('B') ? undefined : `<${name}>`)
const renamedBefore = (piece: string): string | undefined =>
  [...piece.matchAll(before.called)].every(([name]) => known(name) !== undefined)
    ? piece.replaceAll(before.called, (name) => known(name) ?? name)
    : undefined
function texts(letters: readonly string[], count: number, seed: number): readonly string[] {
  const next = seededNumbers(seed)
  return Array.from({ length: count }, () =>
    Array.from({ length: Math.floor(next() * 9) }, () => letters[Math.floor(next() * letters.length)] ?? '').join(''),
  )
}

it('S09 reads the same texts of an ODS file as numbers as the slower patterns did [cap:SH-79]', () => {
  const samples = texts(['0', '7', '.', 'e', 'E', '+', '-', ' '], 20_000, 11)
  expect(samples.filter((text) => before.signed.test(text)).length).toBeGreaterThan(1_000)
  expect(samples.filter((text) => plainNumber.test(text) !== before.plain.test(text))).toEqual([])
  expect(samples.filter((text) => signedNumber.test(text) !== before.signed.test(text))).toEqual([])
})
it('S09 finds the same function names in an ODS formula as the slower pattern did [cap:SH-79]', () => {
  const samples = texts(['A', 'B', 'c', '_', '.', '1', '(', ')', ' ', '+'], 20_000, 12),
    changed = samples.filter((text) => renamedBefore(text) !== text)
  expect(changed.length).toBeGreaterThan(1_000)
  expect(samples.filter((text) => renameCalls(text, known) !== renamedBefore(text))).toEqual([])
})
