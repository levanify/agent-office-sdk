import { isRefusal } from '@office/core'
import { passwordEncryption, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { flatCompound } from './compound-bytes.ts'

const host = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'place' },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
const provider = passwordEncryption({ crypto: globalThis.crypto, password: () => Promise.resolve('secret') })
function oneChainInEveryPart(parts: number, size: number): Uint8Array {
  const stubs = Array.from({ length: parts }, (_, i): readonly [string, Uint8Array] => [`Part${i}`, new Uint8Array()]),
    file = Buffer.from(flatCompound(new Map([['A', new Uint8Array(size)], ...stubs]))),
    rows = (file.readUInt32LE(48) + 1) * 512,
    whole = file.subarray(rows + 128 + 116, rows + 128 + 124)
  for (let i = 2; i <= parts + 1; i++) whole.copy(file, rows + i * 128 + 116)
  return file
}
it('F04 refuses a locked file whose parts all claim the same bytes before it copies them [cap:SH-72]', async () => {
  const answer = await workbooks.openProtected(oneChainInEveryPart(3, 8192), host, {
    name: 'Report.xlsx',
    key: 'vault/report',
    provider,
  })
  expect(isRefusal(answer) ? answer.refused : 'opened').toBe('invalid')
})
