import { createCipheriv, createDecipheriv, createHash } from 'node:crypto'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import {
  passwordEncryption,
  shelfContext,
  type OfficeEncryption,
  type UsageRights,
  type UsageRightsProvider,
} from '@office/draw'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

const container = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1)
const reader: UsageRights = { edit: false, export: false },
  editor: UsageRights = { edit: true, export: false },
  owner: UsageRights = { edit: true, export: true }
const context = shelfContext(),
  host = { context: () => context }
const key = createHash('sha256').update('correct horse').digest()
const joined = (...parts: readonly Uint8Array[]) => new Uint8Array(Buffer.concat(parts))
class Service implements OfficeEncryption {
  readonly people = new Map([
    ['vault/ann', 'ann'],
    ['vault/ben', 'ben'],
    ['vault/cat', 'cat'],
  ])
  readonly policies = new Map<string, ReadonlyMap<string, UsageRights>>()
  readonly #mark = (file: Uint8Array) => createHash('sha256').update(file).digest('hex')
  readonly unlock: OfficeEncryption['unlock'] = (file, { key: handle }) => {
    if (this.#rightsOf(file, handle) === undefined) return Promise.resolve(refuse('not_allowed', 'No access'))
    const cipher = createDecipheriv('aes-256-ctr', key, file.subarray(8, 24))
    return Promise.resolve(joined(cipher.update(file.subarray(24)), cipher.final()))
  }
  readonly lock: OfficeEncryption['lock'] = (file, { key: handle }) =>
    this.#locked(file, new Map([[this.people.get(handle) ?? '', owner]]))
  readonly rights: UsageRightsProvider = {
    of: (file, { key: handle }) => Promise.resolve(this.#rightsOf(file, handle)),
    lock: (file, _request, use) =>
      this.#locked(
        file,
        'keep' in use
          ? this.policies.get(this.#mark(use.keep))
          : new Map(use.policy.map((p) => [p.recipient, p.rights])),
      ),
  }
  #locked(file: Uint8Array, policy: ReadonlyMap<string, UsageRights> | undefined) {
    const start = createHash('md5').update(`${this.policies.size}`).digest(),
      cipher = createCipheriv('aes-256-ctr', key, start),
      locked = joined(container, start, cipher.update(file), cipher.final())
    if (policy !== undefined) this.policies.set(this.#mark(locked), policy)
    return Promise.resolve(locked)
  }
  #rightsOf(file: Uint8Array, handle: string) {
    return this.policies.get(this.#mark(file))?.get(this.people.get(handle) ?? '')
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const why = (value: unknown): string => (isRefusal(value) ? value.refused : 'accepted')
const slide = (title: string) => ({ edit: 'addSlide', layout: 'Title Only', where: 'end', title }) as const
const as = (provider: OfficeEncryption, name: string) => ({ provider, name: 'Plan.pptx', key: `vault/${name}` })
const open = (bytes: Uint8Array, provider: OfficeEncryption, name: string) =>
  decks.openProtected(bytes, host, as(provider, name))
type Deck = ReturnType<typeof decks.create>
const titles = (deck: Deck) =>
  done(deck.read({ what: 'outline' })).outline?.flatMap(({ title }) => /^(.+?) \(/.exec(title)?.[1] ?? [])
const inside = (bytes: Uint8Array) => titles(done(decks.importOffice(bytes, 'Plan.pptx', host)))
const policy = [
  { recipient: 'ann', rights: owner },
  { recipient: 'ben', rights: editor },
  { recipient: 'cat', rights: reader },
]
async function shared() {
  expect('openProtected' in decks).toBe(true)
  const service = new Service(),
    draft = decks.create('Plan', host)
  done(draft.edit([slide('Margin')]))
  const { bytes } = done(await draft.exportProtected(as(service, 'ann'), 'full', policy))
  return { service, bytes }
}
it('F04 P03 applies a usage policy to a deck and gives an editor and a reader exactly their rights [cap:SL-54]', async () => {
  const { service, bytes } = await shared(),
    source = bytes.slice()
  expect(new TextDecoder('latin1').decode(bytes)).not.toContain('ppt/slides')
  const ben = done(await open(bytes, service, 'ben')),
    cat = done(await open(bytes, service, 'cat'))
  expect([ben.rights, cat.rights]).toEqual([editor, reader])
  for (const session of [ben, cat]) {
    expect(why(session.read({ what: 'outline' }))).toBe('accepted')
    expect(why(session.save())).toBe('not_allowed')
    expect(why(session.exportOffice())).toBe('not_allowed')
    expect(why(await session.exportProtected(undefined, 'full', policy))).toBe('not_allowed')
    expect(why(await session.exportProtected(as(service, 'ann')))).toBe('not_allowed')
  }
  const before = cat.read()
  expect(why(cat.edit([slide('Other')]))).toBe('not_allowed')
  expect(why(cat.editAt(0, [slide('Other')]))).toBe('not_allowed')
  expect([why(cat.undo()), why(cat.redo())]).toEqual(['not_allowed', 'not_allowed'])
  expect(why(await cat.exportProtected())).toBe('not_allowed')
  expect([cat.revision, cat.read()]).toEqual([0, before])
  done(ben.edit([slide('Costs')]))
  const saved = done(await ben.exportProtected())
  expect(saved.revision).toBe(1)
  expect(done(await open(saved.bytes, service, 'cat')).rights).toEqual(reader)
  const ann = done(await open(saved.bytes, service, 'ann'))
  expect(ann.rights).toEqual(owner)
  expect(titles(ann)).toEqual(['Margin', 'Costs'])
  expect(why(ann.save())).toBe('accepted')
  const narrower = done(await ann.exportProtected(undefined, 'full', policy.slice(0, 1)))
  expect(why(await open(narrower.bytes, service, 'ben'))).toBe('not_allowed')
  expect(
    inside(done(await service.unlock(narrower.bytes, { name: 'Plan.pptx', key: 'vault/ann', purpose: 'open' }))),
  ).toEqual(['Margin', 'Costs'])
  expect(bytes).toEqual(source)
})
it('F04 P03 counts a withdrawn right at the next save and refuses an unknown recipient [cap:SL-54]', async () => {
  const { service, bytes } = await shared()
  const ben = done(await open(bytes, service, 'ben'))
  done(ben.edit([slide('Costs')]))
  const [mark = ''] = service.policies.keys()
  service.policies.set(mark, new Map([['ann', owner]]))
  expect(why(await ben.exportProtected())).toBe('not_allowed')
  expect(why(await open(bytes, service, 'ben'))).toBe('not_allowed')
  expect(why(await open(bytes, service, 'dan'))).toBe('not_allowed')
  expect(ben.revision).toBe(1)
})
it('F04 P03 never widens access when a provider forgets or widens the policy, fails, answers badly or has no rights [cap:SL-54]', async () => {
  const { service, bytes } = await shared()
  const { lock, unlock, rights } = service
  const secret = () => Promise.reject(new Error('correct horse at vault/ben'))
  const forgets: UsageRightsProvider['lock'] = (file, request) => rights.lock(file, request, { policy: [] })
  const widens: UsageRightsProvider['lock'] = (file, request) =>
    rights.lock(file, request, { policy: policy.map((p) => ({ ...p, rights: owner })) })
  for (const using of [forgets, widens]) {
    const ben = done(await open(bytes, { unlock, lock, rights: { of: rights.of, lock: using } }, 'ben'))
    done(ben.edit([slide('Costs')]))
    expect(why(await ben.exportProtected())).toBe('unsupported')
  }
  for (const [asks, refused] of [
    [secret, 'unsupported'],
    [() => Promise.resolve(undefined), 'not_allowed'],
  ] as const) {
    const answer = await open(bytes, { unlock, lock, rights: { of: asks, lock: rights.lock } }, 'ben')
    expect(why(answer)).toBe(refused)
    expect(isRefusal(answer) ? answer.message : '').not.toMatch(/horse|vault/)
  }
  const unclear = Schema.decodeUnknownSync(Schema.declare((_any): _any is UsageRights => true))({
    edit: 'yes',
    export: 1,
  })
  const vague = done(
    await open(bytes, { unlock, lock, rights: { of: () => Promise.resolve(unclear), lock: rights.lock } }, 'ben'),
  )
  expect(vague.rights).toEqual(reader)
  const plain = { unlock, lock }
  const all = done(await open(bytes, plain, 'ben'))
  expect(all.rights).toEqual(owner)
  expect(why(await all.exportProtected(undefined, 'full', policy))).toBe('unsupported')
})
it('F04 P03 opens and saves a deck with the ordinary password provider and full rights [cap:SL-54]', async () => {
  expect('openProtected' in decks).toBe(true)
  const passwords = new Map([['vault/plan', 'correct horse']]),
    provider = passwordEncryption({
      crypto: globalThis.crypto,
      password: ({ key }) => Promise.resolve(passwords.get(key)),
    }),
    protection = { name: 'Plan.pptx', key: 'vault/plan', provider }
  const draft = decks.create('Plan', host)
  done(draft.edit([slide('Margin')]))
  const { bytes } = done(await draft.exportProtected(protection))
  const again = done(await decks.openProtected(bytes, host, protection))
  expect(again.rights).toEqual(owner)
  expect(titles(again)).toEqual(['Margin'])
  expect(why(again.exportOffice())).toBe('not_allowed')
  expect(why(await decks.openProtected(bytes, host, { ...protection, key: 'vault/other' }))).not.toBe('accepted')
}, 60_000)
