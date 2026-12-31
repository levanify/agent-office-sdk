import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { Schema } from 'effect'
import { isLocalTime } from '@office/core'
import {
  agentOf,
  company,
  whomOf,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const Title = Schema.Struct({ title: Schema.String }),
  Lately = Schema.Struct({
    id: Schema.String,
    at: Schema.optional(Schema.String.check(Schema.isMaxLength(40), isLocalTime)),
    by: Schema.optional(Schema.String),
    review: Schema.optional(Schema.String),
  })
const lately = async (who: Caller, of: Readonly<Record<string, unknown>>) =>
  listIn(await who.do('fetch', { what: 'items', ...of }), 'items', Lately)
describe('lists that are longer than one page', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const paged = async (
    who: Caller,
    more: Readonly<Record<string, unknown>>,
    limit: number,
  ): Promise<readonly string[]> => {
    const titles: string[] = []
    let after: unknown
    for (let turn = 0; turn < 50; turn++) {
      const page = await who.do('fetch', {
        id: acme.shared,
        what: 'items',
        ...more,
        limit,
        ...(after === undefined ? {} : { after }),
      })
      titles.push(...listIn(page, 'items', Title).map((i) => i.title))
      after = page['next']
      if (after === undefined) return titles
    }
    throw new Error('The pages never end')
  }
  const names = ['Zeta', 'alpha', 'İstanbul', 'ÅRE', 'beta', 'Beta', 'same', 'same']

  it('T17 shows everything in the bin page by page, the newest first', async () => {
    for (const title of names)
      good(
        await acme.boss.approve(
          await acme.boss.send('delete', {
            id: await acme.boss.note(title, ['x'], acme.shared),
            changeId: acme.boss.changeId(),
          }),
        ),
      )
    const whole = await paged(acme.boss, { place: 'bin' }, 500)
    expect(whole).toEqual([...names].reverse())
    for (const limit of [1, 3]) expect(await paged(acme.boss, { place: 'bin' }, limit)).toEqual(whole)
  })
  it('T17 shows every file that was shared with somebody page by page', async () => {
    const guest = await joins(office, acme, 'guest'),
      ids = await Promise.all(names.map((title) => acme.boss.note(title, [], acme.shared)))
    for (const id of ids)
      good(
        await acme.boss.approve(
          await acme.boss.send('share', {
            id,
            change: { kind: 'give', to: whomOf(acme, 'guest'), role: 'viewer' },
            changeId: acme.boss.changeId(),
          }),
        ),
      )
    const { id } = await guest.do('create', { type: 'folder', title: 'Own' }),
      whole = await paged(guest, { id, place: 'shared' }, 500)
    expect([...whole].sort()).toEqual([...names].sort())
    for (const limit of [1, 3]) expect(await paged(guest, { id, place: 'shared' }, limit)).toEqual(whole)
  })
  it('T17 shows a folder page by page, whatever letters the names have', async () => {
    const folder = idIn(await acme.boss.do('create', { type: 'folder', title: 'Letters', in: acme.shared }))
    for (const title of names) await acme.boss.note(title, [], folder)
    const whole = await paged(acme.boss, { id: folder }, 500)
    expect([...whole].sort()).toEqual([...names].sort())
    for (const limit of [1, 3]) expect(await paged(acme.boss, { id: folder }, limit)).toEqual(whole)
  })
  it('U04 tells when each file last changed and who did it, and the name only to people who may see its history', async () => {
    const { boss } = acme,
      agent = await agentOf(await joins(office, acme, 'ada', 'editor')),
      vic = await joins(office, acme, 'vic'),
      folder = idIn(await boss.do('create', { type: 'folder', title: 'Lately', in: acme.shared }))
    const typed = await boss.note('Typed', ['x'], folder),
      made = await agent.note('Made by an agent', [], folder),
      [first] = await lately(boss, { id: folder })
    await agent.edit(typed, [{ edit: 'insertLine', after: 'start', line: { text: 'y' } }])
    const now = await lately(boss, { id: folder }),
      found = await boss.do('search', { query: 'Typed' })
    expect(now.map(({ id, by }) => [id, by])).toEqual([
      [made, 'Claude, for ada'],
      [typed, 'Claude, for ada'],
    ])
    expect(first?.by).toBe('Claude, for ada')
    expect(listIn(found, 'results', Lately).find((one) => one.id === typed)?.by).toBe('Claude, for ada')
    good(
      await boss.approve(
        await boss.send('share', {
          id: typed,
          change: { kind: 'give', to: whomOf(acme, 'vic'), role: 'viewer' },
          changeId: boss.changeId(),
        }),
      ),
    )
    const { id } = await vic.do('create', { type: 'folder', title: 'Own' }),
      [only] = await lately(vic, { id, place: 'shared' })
    expect([only?.id, only?.by, only?.at]).toEqual([typed, undefined, now.find((one) => one.id === typed)?.at])
  })
  it('E09 U04 marks a file with a draft that waits for decisions, until the last one is made', async () => {
    const { boss } = acme,
      mia = await joins(office, acme, 'mia', 'editor'),
      folder = idIn(await boss.do('create', { type: 'folder', title: 'Waiting', in: acme.shared })),
      id = await boss.note('Plan', ['a'], folder)
    const draft = idIn(
        await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'ours' } }], { draft: 'new' }),
        'draft',
      ),
      merge = async () => boss.do('merge', { id, draft, baseRevision: 1 }),
      marks = async () => (await lately(mia, { id: folder })).map((one) => one.review)
    expect(await marks()).toEqual([undefined])
    await mia.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'theirs' } }])
    expect(await merge()).toMatchObject({ status: 'needs_review' })
    expect(await marks()).toEqual([draft])
    for (const { item } of listIn(
      await boss.do('fetch', { id, what: 'draft', draft }),
      'clashes',
      Schema.Struct({ item: Schema.String }),
    ))
      await boss.do('decide', { id: draft, decisions: [{ item, choice: 'draft' }] })
    expect(await merge()).toMatchObject({ status: 'merged' })
    expect(await marks()).toEqual([undefined])
  })
})
