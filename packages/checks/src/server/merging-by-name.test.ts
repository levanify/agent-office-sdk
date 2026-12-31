import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import {
  cellsIn,
  clashesIn,
  eitherSide,
  merges,
  openFiles,
  settles,
  sheetWith,
  type Clash,
  type Files,
} from './changed-in-office.ts'
import type { Reply } from '@office/server'
import { agentOf, good, idIn, listIn, saying, type Caller } from './test-office.ts'

const model = [
  ['$ in millions', 'FY25', 'FY26'],
  ['Rent', 10, 12],
  ['Travel', 20, 18],
  ['Costs', '=SUM(B2:B3)', '=SUM(C2:C3)'],
  ['Price', 4, 5],
  ['Volume', 100, 110],
  ['Revenue', '=B5*B6', '=C5*C6'],
]
const set = (at: string, ...values: readonly (readonly (string | number | null)[])[]) => ({
  edit: 'setCells',
  at: `Sheet1!${at}`,
  values,
})
const value = (n: number): unknown => expect.objectContaining({ value: n })

describe('the cases of a merge that have a name', () => {
  let files: Files, boss: Caller, mia: Caller
  beforeAll(async () => {
    files = await openFiles()
    ;({ boss, mia } = files)
  }, 60_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  const start = (title: string): Promise<string> => sheetWith(boss, title, model, files.acme.shared)
  const drafts = async (
    who: Caller,
    id: string,
    edits: readonly Readonly<Record<string, unknown>>[],
  ): Promise<string> => idIn(good(await who.tryEdit(id, edits, { draft: 'new' })), 'draft')
  const asked = async (id: string, draft: string): Promise<readonly Clash[]> => {
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    return clashesIn(boss, id, draft)
  }
  const at = (clashes: readonly Clash[], place: string): readonly Clash[] =>
    clashes.filter((c) => c.place.split(', ').includes(`Sheet1!${place}`))
  const decide = (draft: string, clashes: readonly Clash[], choose: (clash: Clash) => string) =>
    boss.do('decide', { id: draft, decisions: clashes.map((c) => ({ item: c.item, choice: choose(c) })) })

  it('E14 E10 takes nothing of a model converted to thousands while one input is in conflict', async () => {
    const id = await start('Thousands'),
      draft = await drafts(boss, id, [
        set('A1', ['$ in thousands']),
        set('B2', [10_000, 12_000], [20_000, 18_000]),
        set('B5', [4_000, 5_000]),
      ])
    await mia.edit(id, [set('B3', [25])])
    const clashes = await asked(id, draft),
      [conflict] = at(clashes, 'B3')
    expect(conflict).toMatchObject({ choices: ['main', 'draft'], main: value(25), draft: value(20_000) })
    await decide(
      draft,
      clashes.filter((c) => c.item !== conflict?.item),
      eitherSide('draft'),
    )
    expect(await merges(boss, id, draft)).toMatchObject({ status: 'needs_review' })
    expect(await cellsIn(mia, id, 'Sheet1!A1:B3')).toEqual([
      ['$ in millions', 'FY25'],
      ['Rent', 10],
      ['Travel', 25],
    ])
    expect(await settles(boss, id, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect(await cellsIn(mia, id, 'Sheet1!A1:B5')).toEqual([
      ['$ in thousands', 'FY25'],
      ['Rent', 10_000],
      ['Travel', 20_000],
      ['Costs', 30_000],
      ['Price', 4_000],
    ])
  })
  it('E14 shows the error that only both together have, before the merge', async () => {
    const id = await start('Divided'),
      draft = await drafts(boss, id, [set('D2', ['=C2/B2'])])
    await mia.edit(id, [set('B2', [0])])
    const clashes = await asked(id, draft)
    expect(at(clashes, 'D2').map((c) => c.merged)).toContainEqual(expect.objectContaining({ error: '#DIV/0!' }))
    expect(await cellsIn(mia, id, 'Sheet1!B2:D2')).toEqual([[0, 12, null]])
  })
  it('E14 asks for a formula that both sides wrote, and then shows what it comes to when that is neither result', async () => {
    const id = await start('Formula by both'),
      draft = await drafts(boss, id, [set('C4', ['=SUM(C2:C3)*2']), set('C2', [13])])
    await mia.edit(id, [set('C4', ['=SUM(C2:C3)*3']), set('C3', [28])])
    const clashes = await asked(id, draft)
    const both = at(clashes, 'C4'),
      [whose, total] = [2, 1].map((choices) => both.find((c) => c.choices.length === choices))
    expect(both).toHaveLength(2)
    expect(whose).toMatchObject({ choices: ['main', 'draft'], main: value(120), draft: value(62) })
    expect(total).toMatchObject({ choices: ['draft'], main: value(120), draft: value(62), merged: value(82) })
    expect(await settles(boss, id, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect(await cellsIn(mia, id, 'Sheet1!C2:C4')).toEqual([[13], [28], [82]])
  })
  it('E14 looks again when the file, or the draft, moves on during the review', async () => {
    const id = await start('Moves on'),
      draft = await drafts(boss, id, [set('B2', [11])])
    await mia.edit(id, [set('B2', [13])])
    await decide(draft, await asked(id, draft), eitherSide('draft'))
    await mia.edit(id, [set('B2', [14])])
    const again = await asked(id, draft)
    expect(at(again, 'B2')).toMatchObject([{ main: value(14), draft: value(11) }])
    expect(again.map((c) => c.choice)).toContain(undefined)
    await decide(draft, again, eitherSide('draft'))
    good(await boss.tryEdit(id, [set('B2', [99])], { draft, baseRevision: 1 }))
    expect(at(await asked(id, draft), 'B2')).toMatchObject([{ main: value(14), draft: value(99) }])
    expect(await cellsIn(mia, id, 'Sheet1!B2')).toEqual([[14]])
  })
  it.each([
    ['draft', 45],
    ['main', 35],
  ] as const)(
    'E18 shows a row that both added inside one total before it counts twice, and takes the %s',
    async (side, total) => {
      const row = { edit: 'insertRows', before: 'Sheet1!3', values: [['Food', 5, 6]] },
        id = await start(`Same row ${side}`),
        draft = await drafts(boss, id, [row])
      await mia.edit(id, [row])
      const clashes = await asked(id, draft)
      expect(clashes.filter((c) => c.choices.includes('main')).map((c) => [c.place, c.why])).toEqual([
        ['Sheet1!B5, Sheet1!C5', expect.stringContaining('Both together may count something twice')],
      ])
      expect(await cellsIn(mia, id, 'Sheet1!B5')).toEqual([[35]])
      await settles(boss, id, draft, eitherSide(side))
      expect((await cellsIn(mia, id, 'Sheet1!A1:B6')).find(([name]) => name === 'Costs')).toEqual([
        'Costs',
        side === 'draft' ? 40 : total,
      ])
    },
  )
  it('E18 shows a row that both added inside a total of a total as one question, and what every total would come to', async () => {
    const id = await sheetWith(
        boss,
        'Nested',
        [
          ['', 'FY25'],
          ['Rent', 10],
          ['Travel', 20],
          ['Offices', '=SUM(B2:B3)'],
          ['Staff', 100],
          ['All costs', '=SUM(B4:B5)'],
        ],
        files.acme.shared,
      ),
      food = { edit: 'insertRows', before: 'Sheet1!3', values: [['Food', 5]] }
    const draft = await drafts(boss, id, [food])
    await mia.edit(id, [food])
    const clashes = await asked(id, draft)
    expect(clashes.filter((c) => c.choices.includes('main')).map((c) => c.place)).toEqual(['Sheet1!B5'])
    expect(clashes.filter((c) => !c.choices.includes('main')).map((c) => [c.place, c.merged])).toEqual([
      ['Sheet1!B5', value(40)],
      ['Sheet1!B7', value(140)],
    ])
    expect(await settles(boss, id, draft, eitherSide('main'))).toMatchObject({ status: 'closed' })
    expect(await cellsIn(boss, id, 'Sheet1!B2:B7')).toEqual([[10], [5], [20], [35], [100], [135]])
  })
  it('E14 shows that a sentence of the draft was written from a total that has changed, also after its author read the file again', async () => {
    const id = await start('A sentence'),
      agent = await agentOf(boss),
      look = await agent.read(id, { place: 'Sheet1!A4:C4' })
    const draft = idIn(
      good(
        await agent.send('edit', {
          id,
          draft: 'new',
          changeId: agent.changeId(),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          reliedOn: [idIn(look, 'seen')],
          baseRevision: look['revision'],
          edits: [set('A9', ['Costs are $30 million'])],
        }),
      ),
      'draft',
    )
    await mia.edit(id, [set('B2', [15])])
    await agent.read(id, { place: 'Sheet1!A4:C4' })
    const clashes = await asked(id, draft)
    expect(clashes.filter((c) => c.place.includes('4')).map((c) => [c.why, c.main])).toContainEqual([
      saying('The draft was made from this'),
      value(35),
    ])
    expect((await cellsIn(mia, id, 'Sheet1!A1:A9')).flat()).not.toContain('Costs are $30 million')
  })
  it('E14 keeps what the first sentence was written from when the second one was written from the new total', async () => {
    const id = await start('Two sentences'),
      agent = await agentOf(boss),
      total = { place: 'Sheet1!A4:C4' },
      look = await agent.read(id, total)
    const writes = async (basis: Reply, at: string, text: string, draft: string, request: string) =>
      good(
        await agent.send('edit', {
          id,
          draft,
          changeId: agent.changeId(),
          request,
          seen: [idIn(basis, 'seen')],
          reliedOn: [idIn(basis, 'seen')],
          baseRevision: draft === 'new' ? basis['revision'] : 1,
          edits: [set(at, [text])],
        }),
      )
    const one = await writes(look, 'A9', 'Costs are $30 million', 'new', idIn(look, 'request')),
      draft = idIn(one, 'draft')
    await mia.edit(id, [set('B2', [15])])
    const again = await agent.read(id, total)
    await writes(again, 'A10', 'Costs rose to $35 million', draft, idIn(again, 'request'))
    const clashes = await asked(id, draft)
    expect(clashes.filter((c) => c.place.includes('4')).map((c) => [c.why, c.main])).toContainEqual([
      saying('The draft was made from this'),
      value(35),
    ])
  })
  it('E19 shows a line in millions that meets a heading changed to thousands as plain text', async () => {
    const id = await start('Heading'),
      draft = await drafts(boss, id, [{ edit: 'insertRows', before: 'Sheet1!3', values: [['Food', 5, 6]] }])
    await mia.edit(id, [set('A1', ['$ in thousands'])])
    const clashes = await asked(id, draft)
    expect(clashes.filter((c) => c.choices.includes('main')).map((c) => c.why)).toEqual([
      saying('mia changed what numbers here mean'),
    ])
    expect(await cellsIn(mia, id, 'Sheet1!A1:A3')).toEqual([['$ in thousands'], ['Rent'], ['Travel']])
  })
  it('E14 shows the revenue that nobody has seen when one side raised the price and the other the volume', async () => {
    const id = await start('Price and volume'),
      draft = await drafts(boss, id, [set('B6', [200])])
    await mia.edit(id, [set('B5', [5])])
    expect(at(await asked(id, draft), 'B7')).toMatchObject([
      { choices: ['draft'], main: value(500), draft: value(800), merged: value(1_000) },
    ])
    expect(await settles(boss, id, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect(await cellsIn(mia, id, 'Sheet1!B5:B7')).toEqual([[5], [200], [1_000]])
  })
  it('E10 leaves the choice between two numbers with a person who may edit, and takes it back', async () => {
    const id = await start('A choice'),
      draft = await drafts(boss, id, [set('B2', [11])]),
      agent = await agentOf(boss)
    await mia.edit(id, [set('B2', [13])])
    const [conflict] = at(await asked(id, draft), 'B2'),
      item = conflict?.item ?? ''
    expect(
      await agent.send('decide', {
        id: draft,
        decisions: [{ item, choice: 'draft', why: 'It is newer' }],
        changeId: agent.changeId(),
      }),
    ).toMatchObject({ status: 'suggested' })
    expect(await merges(agent, id, draft)).toMatchObject({ status: 'needs_review' })
    const merged = await settles(mia, id, draft, eitherSide('draft'))
    expect(await cellsIn(mia, id, 'Sheet1!B2:B4')).toEqual([[11], [20], [31]])
    good(await mia.send('undo', { of: [idIn(merged, 'change')], changeId: mia.changeId() }))
    expect(await cellsIn(mia, id, 'Sheet1!B2:B4')).toEqual([[13], [20], [33]])
  })
  it('E14 asks about a new row inside a range that the draft clears, never about what the draft itself deleted, and keeps a new row between deleted ones', async () => {
    const isNew = (c: Clash): boolean => c.why.includes('This is new in the file'),
      food = { edit: 'insertRows', before: 'Sheet1!3', values: [['Food', 5, 6]] },
      names = async (id: string) => (await cellsIn(boss, id, 'Sheet1!A1:A7')).flat()
    const deleted = await start('Deleted rows'),
      deletes = await drafts(boss, deleted, [{ edit: 'deleteRows', rows: 'Sheet1!2:3' }])
    await mia.edit(deleted, [set('B5', [7]), food])
    expect((await asked(deleted, deletes)).filter(isNew)).toEqual([])
    await settles(boss, deleted, deletes, eitherSide('draft'))
    expect((await names(deleted)).slice(0, 3)).toEqual(['$ in millions', 'Food', 'Costs'])
    const cleared = await start('Cleared range'),
      clears = await drafts(boss, cleared, [{ edit: 'clearCells', range: 'Sheet1!A2:C3' }])
    await mia.edit(cleared, [food])
    expect((await asked(cleared, clears)).filter(isNew).map((c) => c.place)).toEqual([
      'Sheet1!A3',
      'Sheet1!B3',
      'Sheet1!C3',
    ])
  })
  it('E14 shows every place where a block of the draft meets numbers of others, and takes the rest of the block either way', async () => {
    const id = await start('A block'),
      draft = await drafts(boss, id, [set('B2', [11, 13], [21, 19])])
    await mia.edit(id, [set('B2', [15]), set('C3', [17])])
    const clashes = await asked(id, draft)
    expect(clashes.filter((c) => c.choices.includes('main')).map((c) => [c.place, c.main, c.draft])).toEqual([
      ['Sheet1!B2', value(15), value(11)],
      ['Sheet1!C3', value(17), value(19)],
    ])
    await settles(boss, id, draft, (c) => (c.place === 'Sheet1!B2' ? 'main' : eitherSide('draft')(c)))
    expect(await cellsIn(mia, id, 'Sheet1!B2:C4')).toEqual([
      [15, 13],
      [21, 19],
      [36, 32],
    ])
    expect(
      listIn(await mia.do('fetch', { id, what: 'history' }), 'changes', giving({ via: Schema.String })).filter(
        (c) => c.via === 'merge',
      ),
    ).toHaveLength(1)
  })
})
