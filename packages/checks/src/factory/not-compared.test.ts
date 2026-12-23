import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { acceptedWithout, readAccepted } from '../../factory/release/not-compared.ts'
import { ourRepository } from './small-repository.ts'

const candidates = ['SH-51', 'SH-52', 'SH-53', 'SH-54', 'SH-56', 'SH-70', 'SH-72', 'SH-77', 'DO-65', 'SL-54', 'SL-60']
const accepted = (id: string) => ({ id, why: 'The full Excel copy refuses this pivot', accepted: '2026-12-24' })
const office = (id: string) => ({ id, proof: 'office' as const, why: 'No valid comparison with real Office' })
const missing = [...candidates.map(office), { id: 'SH-51', proof: 'works' as const, why: 'Its test failed' }]
const judged = (list: readonly unknown[], compared: readonly string[] = [], left = missing) =>
  acceptedWithout(readAccepted(JSON.stringify(list)), { missing: left, compared: new Set(compared) })

it('M04 keeps a feature missing in Office until its name is on the list of the owner', () => {
  expect(judged([])).toEqual({ accepted: [], errors: [], missing })
  const { accepted: named, errors, missing: left } = judged([accepted('SH-52')])
  expect(errors).toEqual([])
  expect(named.map(({ id }) => id)).toEqual(['SH-52'])
  expect(left).toEqual(missing.filter(({ id }) => id !== 'SH-52'))
})

it('M04 accepts all eleven names only for the comparison with Office and leaves a failed test missing', () => {
  const { accepted: named, errors, missing: left } = judged(candidates.map(accepted))
  expect([named.length, errors]).toEqual([11, []])
  expect(left).toEqual([{ id: 'SH-51', proof: 'works', why: 'Its test failed' }])
})

it('M04 refuses any other name, a name that stands twice and a feature that Office did compare', () => {
  const other = judged([accepted('SH-55')], [], [...missing, office('SH-55')])
  expect(other.errors.join('\n')).toContain('SH-55')
  expect(other.missing.map(({ id }) => id)).toContain('SH-55')
  expect(judged([accepted('SH-52'), accepted('SH-52')]).errors.join('\n')).toContain('SH-52 stands twice')
  const compared = judged(
    [accepted('SH-56')],
    ['SH-56'],
    missing.filter(({ id }) => id !== 'SH-56'),
  )
  expect(compared.errors.join('\n')).toContain('SH-56 was compared with Office')
  expect(compared.accepted).toEqual([])
})

it.each([
  ['no reason', { id: 'SH-51', accepted: '2026-12-24' }],
  ['an empty reason', { id: 'SH-51', why: ' ', accepted: '2026-12-24' }],
  ['no date', { id: 'SH-51', why: 'Refused' }],
  ['a day that does not exist', { id: 'SH-51', why: 'Refused', accepted: '2026-02-30' }],
])('M04 refuses an accepted feature with %s', (_, one) => {
  expect(() => readAccepted(JSON.stringify([one]))).toThrow()
})

it('M04 reads the list that is recorded today', async () => {
  const text = await readFile(join(ourRepository, 'docs/coverage/evidence/not-compared.json'), 'utf8')
  const ids = readAccepted(text).map(({ id }) => id)
  expect(ids.filter((id) => !candidates.includes(id))).toEqual([])
})
