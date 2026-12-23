import { isRefusal, type Refusal } from '@office/core'
import * as office from '@office/doc'
import { expect, it } from 'vitest'
import { compoundParts, flatCompound } from './compound-bytes.ts'
import { lockedParts, unlockedFile } from './office-lock.ts'

const { documents, passwordEncryption } = office
const secret = 'Zürich 東京 7!'
let ids = 0
const host = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => `place${++ids}` },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const why = (value: unknown) => (isRefusal(value) ? value.refused : 'opened')
function plan(password: string | undefined, name = 'Plan.docx') {
  const asked: string[] = [],
    provider = passwordEncryption({
      crypto: globalThis.crypto,
      password: ({ purpose }) => {
        asked.push(purpose)
        return Promise.resolve(password)
      },
    })
  return { asked, protection: { provider, name, key: 'vault/plan' } }
}
function draft(text: string) {
  const file = documents.create('Plan', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: text }] }]))
  return file
}
const textOf = (bytes: Uint8Array) =>
  done(done(documents.importOffice(bytes, 'Plan.docx', host)).read()).text?.map((entry) => entry.text)

it('F04 opens a Word file that an independent writer locked and saves one that an independent reader opens [cap:DO-65]', async () => {
  expect(Object.keys(office)).toContain('passwordEncryption')
  const { asked, protection } = plan(secret),
    file = flatCompound(lockedParts(done(draft('Confidential margin').exportOffice()).bytes, secret)),
    session = done(await documents.openProtected(file, host, protection))
  done(session.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Approved' }] }]))
  const saved = done(await session.exportProtected()),
    parts = new Map(compoundParts(saved.bytes).map((part) => [part.path, part.bytes]))
  expect(textOf(unlockedFile(parts, secret))).toEqual(['Confidential margin', 'Approved'])
  expect(() => unlockedFile(parts, 'other')).toThrow()
  expect(asked).toEqual(['open', 'save'])
}, 60_000)
it('F04 refuses a wrong or missing password, a foreign ending and damaged protection of a Word file [cap:DO-65]', async () => {
  expect(Object.keys(office)).toContain('passwordEncryption')
  const plain = done(draft('Confidential margin').exportOffice()).bytes,
    parts = lockedParts(plain, secret),
    file = flatCompound(parts),
    changed = Buffer.from(parts.get('EncryptedPackage') ?? [])
  changed.writeUInt8(changed.readUInt8(40) ^ 1, 40)
  const damaged = flatCompound(new Map([...parts, ['EncryptedPackage', changed]]))
  for (const [bytes, password, name, expected] of [
    [file, 'other', 'Plan.docx', 'wrong_password'],
    [file, undefined, 'Plan.docx', 'not_allowed'],
    [file, '', 'Plan.docx', 'not_allowed'],
    [file, secret, 'Plan.txt', 'invalid'],
    [damaged, secret, 'Plan.docx', 'invalid'],
    [file.slice(0, 4096), secret, 'Plan.docx', 'invalid'],
    [flatCompound(new Map([['WordDocument', changed]])), secret, 'Plan.docx', 'unsupported'],
    [plain, secret, 'Plan.docx', 'invalid'],
  ] as const) {
    const answer = await documents.openProtected(bytes, host, plan(password, name).protection)
    expect(why(answer)).toBe(expected)
    if (isRefusal(answer)) expect(answer.message).not.toContain(secret)
  }
}, 60_000)
