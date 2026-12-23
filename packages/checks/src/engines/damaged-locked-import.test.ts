import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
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
  const session = workbooks.create('Plan', host())
  done(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }]))
  const plain = damaged(
      done(session.exportOffice()).bytes,
      'xl/styles.xml',
      'patternType="gray125"',
      'patternType="striped"',
    ),
    file = flatCompound(lockedParts(plain, password)),
    answer = await workbooks.importEncrypted(file, { name: 'Plan.xlsx', key: 'vault/plan' }, host(), {
      crypto: globalThis.crypto,
      password: () => Promise.resolve(password),
    })
  expect(answer).toMatchObject({ refused: 'invalid', message: expect.stringMatching(/could not read this file/) })
}, 60_000)
it('F04 refuses a protected deck that is damaged inside as an answer and never as an exception [cap:SL-54]', async () => {
  const session = decks.create('Plan', host())
  done(session.edit([{ edit: 'addSlide', layout: 'Blank', where: 'end' }]))
  const plain = damaged(
      done(session.exportOffice()).bytes,
      'ppt/presentation.xml',
      /<p:sldId id="\d+"/,
      '<p:sldId id="first"',
    ),
    locked = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1),
    provider = { lock: () => Promise.resolve(locked), unlock: () => Promise.resolve(plain) },
    answer = await decks.openProtected(locked, 'Plan.pptx', host(), { provider, keyHandle: 'vault/plan' })
  expect(answer).toMatchObject({ refused: 'invalid', message: expect.stringMatching(/could not read this file/) })
})
