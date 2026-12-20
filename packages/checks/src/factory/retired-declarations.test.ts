import { expect, it } from 'vitest'
import { assess, record } from '../../factory/expanded/assess.ts'

it('M04 requires a live replacement and a verified baseline identity to retire a server declaration', () => {
  const id = 'WORK-H4', path = 'packages/server/src/live/ws.d.ts', digest = '1'.repeat(64)
  const implementation = 'packages/server/src/deploy/listening.ts', file = 'packages/checks/src/server/bun-listener.test.ts'
  const title = 'V01 counts connections [cap:WORK-H4]'
  const change = {
    id, stage: 'partial', sources: [{ path: implementation, digest }], tests: [{ file, title, digest, covers: ['behavior'] }],
    receipts: [{ kind: 'red', report: { path: 'proof.json', digest } }], retiredDeclarations: [{ path, digest }],
  }
  const result = record.safeParse(change)
  expect(result.success).toBe(true)
  if (!result.success) throw result.error
  const files = new Map([[implementation, digest], [file, digest]])
  const input = {
    specs: [{ id, required: [], parents: [] }], files, before: new Map([[path, digest]]),
    changed: [implementation, file, path], titles: [{ file, title }], ran: undefined,
  }
  const claim = result.data
  const valid = { ...input, claims: [claim] }
  expect(assess(valid).errors).toEqual([])
  expect(assess({ ...input, claims: [record.parse({ ...change, retiredDeclarations: undefined })] }).errors.join(' ')).toContain(path)
  expect(assess({ ...valid, before: new Map([[path, '2'.repeat(64)]]) }).errors.join(' ')).toContain(path)
  expect(assess({ ...valid, files: new Map([...files, [path, digest]]) }).errors.join(' ')).toContain(path)
  expect(assess({ ...valid, changed: [file, path] }).errors.join(' ')).toContain(path)
  expect(assess({ ...input, claims: [{ ...claim, receipts: [] }] }).errors.join(' ')).toContain(path)
  expect(assess({ ...input, claims: [{ ...claim, retiredDeclarations: [{ path, digest }, { path, digest }] }] }).errors.join(' ')).toContain(path)
  for (const name of [implementation, file, 'packages/doc/src/script.d.ts', 'packages/server/src/../file.d.ts']) {
    expect(record.safeParse({ ...change, retiredDeclarations: [{ path: name, digest }] }).success).toBe(false)
  }
})
