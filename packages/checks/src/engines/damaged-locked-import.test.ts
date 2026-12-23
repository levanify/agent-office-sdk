import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { passwordEncryption, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { flatCompound } from './compound-bytes.ts'
import { lockedParts } from './office-lock.ts'

const password = 'correct horse'
function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-23T13:00:00.000Z',
      author: 'u_1',
      ids: { next: () => 'item' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function damaged(file: Uint8Array, path: string, good: string | RegExp, bad: string): Uint8Array {
  const pack = OfficePackage.open(file),
    text = pack.text(path) ?? ''
  expect(text).toMatch(good)
  pack.setBytes(path, new TextEncoder().encode(text.replace(good, bad)))
  return pack.save()
}
it('F04 refuses an encrypted workbook that is damaged inside as an answer and never as an exception [cap:SH-72]', async () => {
  expect('openProtected' in workbooks).toBe(true)
  const session = workbooks.create('Plan', host())
  done(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }]))
  const plain = damaged(
      done(session.exportOffice()).bytes,
      'xl/styles.xml',
      'patternType="gray125"',
      'patternType="striped"',
    ),
    file = flatCompound(lockedParts(plain, password)),
    provider = passwordEncryption({ crypto: globalThis.crypto, password: () => Promise.resolve(password) }),
    answer = await workbooks.openProtected(file, host(), { name: 'Plan.xlsx', key: 'vault/plan', provider })
  expect(answer).toHaveProperty('refused', 'invalid')
  expect(answer).toHaveProperty('message', expect.stringMatching(/could not read this file/))
}, 60_000)
