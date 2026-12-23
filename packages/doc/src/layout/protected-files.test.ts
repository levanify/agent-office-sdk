import { createCipheriv, createDecipheriv, createHash } from 'node:crypto'
import { isRefusal, refuse } from '@office/core'
import { expect, it } from 'vitest'
import { documents, type DocumentEdit } from '../public.ts'
import { done, host } from './section-widths.cases.ts'

const container = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1)
const secrets = new Map([
  ['vault/finance', 'correct horse'],
  ['vault/other', 'wrong staple'],
])
const keyOf = (handle: string) =>
  createHash('sha256')
    .update(secrets.get(handle) ?? '')
    .digest()
const proofOf = (key: Uint8Array) => createHash('sha256').update(key).digest().subarray(0, 16)
const joined = (...parts: readonly Uint8Array[]) => new Uint8Array(Buffer.concat(parts))
interface Asked {
  readonly key: string
}
const lock = (file: Uint8Array, { key: handle }: Asked) => {
  const key = keyOf(handle),
    cipher = createCipheriv('aes-256-ctr', key, new Uint8Array(16))
  return Promise.resolve(joined(container, proofOf(key), cipher.update(file), cipher.final()))
}
const unlock = (file: Uint8Array, { key: handle }: Asked) => {
  const key = keyOf(handle),
    cipher = createDecipheriv('aes-256-ctr', key, new Uint8Array(16))
  return Promise.resolve(
    proofOf(key).equals(file.subarray(8, 24))
      ? joined(cipher.update(file.subarray(24)), cipher.final())
      : refuse('not_allowed', 'This key does not open the file'),
  )
}
const provider = { lock, unlock }
const finance = { provider, name: 'Plan.docx', key: 'vault/finance' }
const insert = (paragraph: string): DocumentEdit => ({ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph }] })
const why = (value: unknown) => (isRefusal(value) ? [value.refused, value.message] : ['accepted', ''])
async function sealed(text = 'Confidential margin') {
  const draft = documents.create('Plan', host)
  done(draft.edit([insert(text)]))
  return done(await draft.exportProtected(finance))
}
const textOf = (bytes: Uint8Array) =>
  done(done(documents.importOffice(bytes, 'Plan.docx', host)).read()).text?.map((e) => e.text)

it('F04 opens a protected Word file with permission, edits it and writes output that only the same credential opens [cap:DO-65]', async () => {
  expect(Object.keys(documents)).toContain('openProtected')
  const first = await sealed()
  expect(first.bytes.slice(0, 8)).toEqual(container)
  expect(new TextDecoder().decode(first.bytes)).not.toContain('Confidential')
  const session = done(await documents.openProtected(first.bytes, host, finance))
  done(session.edit([insert('Approved')]))
  const next = done(await session.exportProtected())
  expect(next.revision).toBe(1)
  const plain = await unlock(next.bytes, finance)
  if (isRefusal(plain)) throw Error('The credential did not open the output')
  expect(textOf(plain)).toEqual(['Confidential margin', 'Approved'])
  expect(why(session.exportOffice())[0]).toBe('not_allowed')
  expect(why(session.exportAs('rtf'))[0]).toBe('not_allowed')
  const other = { ...finance, key: 'vault/other' }
  const denied = await documents.openProtected(next.bytes, host, other)
  expect(why(denied)).toEqual(['not_allowed', 'This key does not open the file'])
  expect(await unlock(next.bytes, finance)).toEqual(plain)
})
it('F04 refuses unprotected input, a damaged result and a failing provider without showing its secrets [cap:DO-65]', async () => {
  expect(Object.keys(documents)).toContain('openProtected')
  const { bytes } = await sealed()
  let calls = 0
  const counted = { lock, unlock: (file: Uint8Array, asked: Asked) => (calls++, unlock(file, asked)) }
  const plain = await unlock(bytes, finance)
  if (isRefusal(plain)) throw Error('The credential did not open the output')
  const open = (file: Uint8Array, using: typeof provider) =>
    documents.openProtected(file, host, { ...finance, provider: using })
  expect(why(await open(plain, counted))[0]).toBe('invalid')
  expect(calls).toBe(0)
  const fails = () => Promise.reject(new Error('correct horse at vault/finance'))
  for (const using of [
    { lock, unlock: fails },
    { lock, unlock: () => Promise.resolve(Uint8Array.of(1, 2, 3)) },
  ]) {
    const [refused, message = ''] = why(await open(bytes, using))
    expect(refused).toBe('unsupported')
    expect(message).not.toMatch(/horse|vault/)
  }
})
it('F04 returns protected bytes only after they restore the captured revision [cap:DO-65]', async () => {
  expect(Object.keys(documents)).toContain('openProtected')
  const draft = documents.create('Plan', host)
  done(draft.edit([insert('Before')]))
  const wrong = [
    { unlock, lock: (file: Uint8Array) => Promise.resolve(file) },
    { unlock, lock: () => Promise.resolve(Uint8Array.of(1)) },
    { unlock, lock: () => Promise.reject(new Error('correct horse')) },
    { unlock: () => Promise.resolve(new Uint8Array()), lock },
    { unlock: () => Promise.resolve(Uint8Array.of(0x50, 0x4b)), lock },
  ]
  for (const using of wrong) {
    const [refused, message = ''] = why(await draft.exportProtected({ ...finance, provider: using }))
    expect(refused).toBe('unsupported')
    expect(message).not.toContain('horse')
  }
  expect(why(await draft.exportProtected())[0]).toBe('invalid')
  const pending = draft.exportProtected(finance)
  done(draft.edit([insert('After')]))
  const written = done(await pending)
  expect(written.revision).toBe(1)
  expect(textOf(done(await unlock(written.bytes, finance)))).toEqual(['Before'])
  draft.dispose()
  expect(why(await draft.exportProtected(finance))[0]).toBe('deleted')
})
