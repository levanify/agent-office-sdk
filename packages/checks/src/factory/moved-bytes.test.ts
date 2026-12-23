import { expect, it } from 'vitest'
import { assess, record } from '../../factory/expanded/assess.ts'
import { reviewTest } from '../../factory/expanded/proof.ts'

const before = 'packages/sheet/src/layout/mixing.ts',
  now = 'packages/sheet/src/calculator/mixing.ts',
  file = 'packages/sheet/src/calculator/mixing.test.ts',
  title = 'S06 mixes two colours [cap:SH-24]'
const digest = '1'.repeat(64),
  changed = '2'.repeat(64)
const claim = {
  id: 'SH-24',
  stage: 'partial',
  sources: [{ path: now, digest }],
  movedFiles: [{ path: before, digest, now }],
  tests: [{ file, title, digest, covers: ['behavior'] }],
  receipts: [{ kind: 'red', report: { path: 'proof.json', digest } }],
}
const world = {
  specs: [{ id: 'SH-24', required: [], parents: [] }],
  files: new Map([
    [now, digest],
    [file, digest],
  ]),
  before: new Map([[before, digest]]),
  changed: [before, now, file],
  titles: [{ file, title }],
  ran: undefined,
}
const errorsOf = (patch: object, inside: object = {}): string => {
  const result = record.safeParse({ ...claim, ...patch })
  expect(result.success).toBe(true)
  if (!result.success) return ''
  return assess({ ...world, ...inside, claims: [result.data] }).errors.join('\n')
}

it('M04 accepts a product file that moved whole only while it is claimed and first failed [cap:WORK-G1]', () => {
  expect(record.safeParse(claim).success).toBe(true)
  expect(errorsOf({})).toBe('')
  expect(errorsOf({ movedFiles: undefined })).toContain(before)
  expect(errorsOf({ receipts: [] })).toContain(before)
  expect(errorsOf({}, { before: new Map([[before, changed]]) })).toContain(before)
  expect(errorsOf({}, { changed: [before, file] })).toContain(before)
  expect(errorsOf({}, { files: new Map([...world.files, [before, digest]]) })).toContain(before)
  expect(errorsOf({}, { files: new Map([[file, digest]]) })).toContain(before)
  expect(errorsOf({}, { before: new Map([...world.before, [now, digest]]) })).toContain(before)
  expect(errorsOf({ sources: [{ path: file, digest }] })).toContain(before)
  expect(errorsOf({ movedFiles: [...claim.movedFiles, ...claim.movedFiles] })).toContain(before)
})

it('M04 refuses a moved file with one changed byte even when its new content is claimed [cap:WORK-G1]', () => {
  const files = new Map([
    [now, changed],
    [file, digest],
  ])
  expect(errorsOf({ sources: [{ path: now, digest: changed }] }, { files })).toContain('unproven move of ' + before)
})

it('M04 refuses a moved file that left its package, changed its name or is not a product file [cap:WORK-G1]', () => {
  const accepts = (path: string, to: string): boolean =>
    record.safeParse({ ...claim, movedFiles: [{ path, digest, now: to }] }).success
  expect(accepts(before, now)).toBe(true)
  for (const [path, to] of [
    [before, 'packages/doc/src/layout/mixing.ts'],
    [before, 'packages/sheet/src/calculator/blending.ts'],
    [before, before],
    ['packages/checks/src/engines/mixing.ts', 'packages/checks/src/decks/mixing.ts'],
    ['packages/sheet/src/layout/mixing.test.ts', 'packages/sheet/src/calculator/mixing.test.ts'],
    ['packages/sheet/src/../mixing.ts', now],
  ] as const)
    expect(accepts(path, to)).toBe(false)
  expect(reviewTest('packages/checks/src/factory/moved-bytes.test.ts')).toBe(true)
})
