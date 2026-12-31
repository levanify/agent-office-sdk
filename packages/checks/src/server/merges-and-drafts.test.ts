import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { fileWorkers, joinedTypes, type Office } from '@office/server'
import {
  agentOf,
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Clash = giving({
    item: Schema.String,
    place: Schema.String,
    choices: Schema.Array(Schema.String),
    choice: Schema.optional(Schema.String),
    holds: Schema.optional(Schema.Finite),
    before: Schema.optional(Schema.Unknown),
    main: Schema.optional(Schema.Unknown),
    draft: Schema.optional(Schema.Unknown),
    merged: Schema.optional(Schema.Unknown),
  })
type Clash = typeof Clash.Type
const upTo = (n: number): readonly number[] => Array.from({ length: n }, (_, i) => i + 1)
const clashesOf = async (who: Caller, id: string, draft: string) =>
  listIn(await who.do('fetch', { id, what: 'draft', draft, limit: 500 }), 'clashes', Clash)
const decides = async (who: Caller, id: string, draft: string): Promise<void> => {
  for (const {
    item,
    choices: [choice = ''],
  } of (await clashesOf(who, id, draft)).filter((c) => c.choice === undefined))
    await who.do('decide', { id: draft, decisions: [{ item, choice }] })
}
describe('what a merge asks and what a draft holds', () => {
  let place: Place, office: Office, acme: Company, mia: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    mia = await joins(office, acme, 'mia', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  it('E09 merges only when everything that the draft rests on was looked at, also the last of 70 places', async () => {
    const { boss } = acme,
      source = await boss.note('Seventy', upTo(70), acme.shared),
      id = await boss.note('Rests on them', ['x'], acme.shared),
      look = await boss.read(source),
      request = idIn(look, 'request')
    const draft = idIn(
        await boss.do('edit', {
          id,
          draft: 'new',
          request,
          seen: [idIn(look, 'seen')],
          baseRevision: 1,
          edits: [{ edit: 'setLine', at: 'L1', to: { text: 'their sum' } }],
        }),
        'draft',
      ),
      merge = () => boss.do('merge', { id, draft, baseRevision: 1 })
    await mia.edit(
      source,
      upTo(70).map((n) => ({ edit: 'setLine', at: `L${n}`, to: { number: n + 1_000 } })),
    )
    expect(await merge()).toMatchObject({ status: 'needs_review' })
    const all = await clashesOf(boss, id, draft)
    for (const { item } of all.slice(0, -1))
      await boss.do('decide', { id: draft, decisions: [{ item, choice: 'draft' }] })
    expect(await merge()).toMatchObject({ status: 'needs_review' })
    await decides(boss, id, draft)
    for (const n of upTo(12)) {
      await mia.edit(source, [{ edit: 'setLine', at: `L${n}`, to: { number: 5_000 } }])
      expect([n, await merge()]).toMatchObject([n, { status: 'needs_review' }])
      expect((await clashesOf(boss, id, draft)).filter((c) => c.choice === undefined)).toHaveLength(1)
      await decides(boss, id, draft)
    }
    expect(await merge()).toMatchObject({ status: 'merged' })
  })
  it('E09 answers a repeated draft edit from the draft as it was then', async () => {
    const { boss } = acme,
      id = await boss.note('Published', ['p'], acme.shared)
    for (const text of ['q', 'r']) await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text } }])
    const started = await boss.edit(id, [{ edit: 'insertLine', after: 'L1', line: { text: 'kept' } }], {
        draft: 'new',
      }),
      draft = idIn(started, 'draft'),
      look = await boss.read(id, { draft })
    const wish = {
        id,
        draft,
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        baseRevision: 1,
        edits: [{ edit: 'setLine', at: 'L2', to: { text: 'first' } }],
        changeId: boss.changeId(),
      },
      first = await boss.do('edit', wish)
    await boss.edit(id, [{ edit: 'setLine', at: 'L2', to: { text: 'second' } }], { draft, baseRevision: 2 })
    expect(first).toMatchObject({ changes: [{ place: 'L2', now: { value: 'first' } }] })
    const again = await boss.do('edit', wish)
    expect([again['changes'], again['revision'], again['draft']]).toEqual([first['changes'], first['revision'], draft])
  })
  it('E09 gives the published file no new name from a private draft', async () => {
    const { boss } = acme,
      id = await boss.note('Its name', ['a'], acme.shared),
      draft = idIn(await boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'b' } }], { draft: 'new' }), 'draft')
    for (const which of [draft, 'new'])
      expect(await boss.tryEdit(id, [{ edit: 'rename', title: 'Another name' }], { draft: which })).toMatchObject({
        refused: 'unsupported',
      })
    expect((await boss.read(id))['title']).toBe('Its name')
  })
  it('T03 refuses an edit that rests on what a closed, large file said in its newest version', async () => {
    const { boss } = acme,
      id = idIn(
        await boss.do('create', {
          type: 'document',
          title: 'Large',
          from: await boss.note('To copy', [`${'long '.repeat(120_000)}`, 'b'], acme.shared),
          in: acme.shared,
        }),
      )
    await place.database.ask('update artifact set server_until = null where id = $1', [id])
    const later = openOffice(place),
      [boss2, agent] = [boss.on(later), (await agentOf(boss)).on(later)]
    try {
      const look = await boss2.read(id, { place: 'L2', revision: 0 })
      await agent.edit(id, [{ edit: 'setLine', at: 'L2', to: { text: 'c' } }])
      expect(
        await boss2.send('edit', {
          id,
          changeId: boss2.changeId(),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: 0,
          edits: [{ edit: 'insertLine', after: 'start', line: { text: 'it says b' } }],
        }),
      ).toMatchObject({ refused: 'changed_since' })
    } finally {
      await later.close()
    }
  })
})
describe('what a merge of a spreadsheet asks', () => {
  let place: Place, office: Office, acme: Company, mia: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, {
      types: await joinedTypes(fontFolder),
      workshop: fileWorkers(fontFolder, () => undefined),
    })
    acme = await company(office, 'acme')
    mia = await joins(office, acme, 'mia', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  it.each([
    ['both sides moved', '=$A$1*$B$1', 3, 5],
    ['came out as an error', '=1/($A$1-$B$1)', 5, 5],
  ] as const)(
    'E09 counts all 30 results that %s, and asks again when the last one changes',
    async (_, formula, ours, theirs) => {
      const { boss } = acme,
        id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Thirty', in: acme.shared }))
      await boss.edit(id, [
        { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 2]] },
        { edit: 'setCells', at: 'Sheet1!C1', values: upTo(29).map(() => [formula]) },
        { edit: 'setCells', at: 'Sheet1!C30', values: [[`${formula}+D1*0`]] },
      ])
      const draft = idIn(
          await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[theirs]] }], { draft: 'new' }),
          'draft',
        ),
        merge = async () => good(await boss.send('merge', { id, draft, baseRevision: 1, changeId: boss.changeId() }))
      await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[ours]] }])
      expect(await merge()).toMatchObject({ status: 'needs_review' })
      const all = await clashesOf(boss, id, draft),
        [whole] = all.filter((c) => c.holds !== undefined),
        read: Clash[] = []
      for (let after: unknown = '0'; typeof after === 'string';) {
        const page = await boss.do('fetch', { id, what: 'draft', draft, place: whole?.item, after, limit: 4 })
        read.push(...listIn(page, 'clashes', Clash))
        after = page['next']
      }
      expect([all.length, whole?.holds, read.length]).toEqual([21, 10, 10])
      expect([...all.filter((c) => c !== whole), ...read].map((c) => c.place).sort()).toEqual(
        upTo(30)
          .map((n) => `Sheet1!C${n}`)
          .sort(),
      )
      for (const { before, main, draft: drafted, merged } of read)
        for (const side of [before, main, drafted, merged]) expect(side).toMatchObject(expect.anything())
      expect(await mia.send('fetch', { id, what: 'draft', draft, place: 'i_nothing' })).toMatchObject({
        refused: 'not_found',
      })
      for (const { item } of all.slice(0, -1))
        await boss.do('decide', { id: draft, decisions: [{ item, choice: 'draft' }] })
      expect(await merge()).toMatchObject({ status: 'needs_review' })
      await decides(boss, id, draft)
      await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!C30', values: [['=$A$1*$B$1+1000/0']] }])
      expect(await merge()).toMatchObject({ status: 'needs_review' })
      await decides(boss, id, draft)
      expect(await merge()).toMatchObject({ status: 'merged' })
      expect(numberIn(await boss.read(id))).toBeGreaterThan(3)
    },
    60_000,
  )
})
