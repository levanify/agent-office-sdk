import { expect, it } from 'vitest'
import { comparedUnder, readUnder, type OfficeRows } from '../../factory/release/compared-under.ts'

const frozen = 'a'.repeat(40),
  earlier = 'b'.repeat(40)
const list = [
  { id: 'SH-47-EXT', under: 'SH-47', parts: ['linked workbook after a refresh'] },
  { id: 'SH-60-EXT', under: 'SH-60', parts: ['fitted line on a second axis', 'paired error bars'] },
  { id: 'DO-51-EXT', under: 'DO-51', parts: ['REF field', 'SEQ field', 'IF field'] },
]
const missing = [
  ...list.map(({ id }) => ({ id, proof: 'office' as const, why: 'No valid comparison with real Office is recorded' })),
  { id: 'SH-47-EXT', proof: 'speed' as const, why: 'Did not run' },
]
const receipt = (id: string, operations: readonly string[], build = frozen): OfficeRows => ({ id, build, operations })
const all = [
  receipt('SH-47', ['Stored answers of a linked workbook after a refresh']),
  receipt('SH-60', ['A fitted line on a second axis', 'Two series with paired error bars']),
  receipt('DO-51', ['A REF field', 'A SEQ field', 'An IF field']),
]
const under = (receipts: readonly OfficeRows[], named: unknown = list, build: string | undefined = frozen) =>
  comparedUnder(readUnder(JSON.stringify(named)), { missing, receipts, build })

it('M04 counts an extra part as compared under its main feature, apart from proven and exempt [cap:WORK-G1]', () => {
  const { compared, errors, missing: left } = under(all)
  expect(errors).toEqual([])
  expect(compared.map(({ id, under: main }) => [id, main])).toEqual([
    ['SH-47-EXT', 'SH-47'],
    ['SH-60-EXT', 'SH-60'],
    ['DO-51-EXT', 'DO-51'],
  ])
  expect(left).toEqual([{ id: 'SH-47-EXT', proof: 'speed', why: 'Did not run' }])
})

it('M04 keeps an extra part missing when the comparison of the main feature does not name all of it [cap:WORK-G1]', () => {
  const { compared, missing: left } = under([...all.slice(0, 2), receipt('DO-51', ['A REF field', 'A SEQ field'])])
  expect(compared.map(({ id }) => id)).toEqual(['SH-47-EXT', 'SH-60-EXT'])
  expect(left.find(({ id }) => id === 'DO-51-EXT')?.why).toContain('IF field')
})

it('M04 refuses a fourth name, another main feature and a main feature without a receipt of the frozen commit [cap:WORK-G1]', () => {
  const fourth = { id: 'SL-64-EXT', under: 'SL-64', parts: ['a picture'] }
  expect(under(all, [...list, fourth]).errors.join('\n')).toContain('SL-64-EXT')
  expect(under(all, [{ ...list[0], under: 'SH-60' }, ...list.slice(1)]).errors.join('\n')).toContain('SH-47-EXT')
  for (const seen of [
    under(all.slice(1)),
    under([receipt('SH-47', ['Stored answers of a linked workbook after a refresh'], earlier), ...all.slice(1)]),
  ]) {
    expect(seen.errors.join('\n')).toContain('SH-47 has no receipt')
    expect(seen.compared.map(({ id }) => id)).not.toContain('SH-47-EXT')
  }
  const nobodyRan = under(all, list, '')
  expect([nobodyRan.compared, nobodyRan.errors.length]).toEqual([[], 3])
})
