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
  textsOf,
  type Files,
} from './changed-in-office.ts'
import { agentOf, anyText, whomOf, good, idIn, joins, listIn, saying, type Caller } from './test-office.ts'

const Shown = giving({ value: Schema.Unknown })
const set = (at: string, value: string | number) => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] })
const total = (artifact: string) => ({
  edit: 'linkTo',
  at: 'Slide 1/Title 1',
  part: { find: 'X' },
  artifact,
  address: 'Sheet1!B4',
})

describe('a draft over several files', () => {
  let files: Files, boss: Caller, mia: Caller, finance: string
  beforeAll(async () => {
    files = await openFiles()
    ;({ boss, mia } = files)
    finance = good(await files.office.settings.addWorkspace(boss.key, 'Finance', 'UTC')).id
  }, 60_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  const modelIn = (title: string, into: string): Promise<string> =>
    sheetWith(
      boss,
      title,
      [
        ['Price', 'Cost'],
        ['Rent', 10],
        ['Travel', 0],
        ['Costs', '=SUM(B2:B3)'],
      ],
      into,
    )
  const deckIn = async (title: string): Promise<string> => {
    const id = idIn(await boss.do('create', { type: 'deck', title, in: files.acme.shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Costs are X' }])
    return id
  }
  const both = async (
    title: string,
    into = files.acme.shared,
  ): Promise<{ readonly model: string; readonly deck: string; readonly draft: string }> => {
    const model = await modelIn(`${title}, model`, into),
      deck = await deckIn(`${title}, deck`),
      draft = idIn(await boss.edit(model, [set('B2', 12)], { draft: 'new' }), 'draft')
    await boss.edit(deck, [total(model)], { draft, baseRevision: 0 })
    return { model, deck, draft }
  }
  const trace = async (who: Caller, id: string, more: Readonly<Record<string, unknown>> = {}) =>
    listIn(
      await who.do('fetch', { id, what: 'trace', ...more }),
      'sources',
      giving({ state: Schema.optional(Schema.String) }),
    ).map((s) => s.state)

  it('E09 L05 shows in the deck what the model of the same draft will say, and saves the model first', async () => {
    const { model, deck, draft } = await both('One state')
    expect(await textsOf(boss, deck, { draft })).toEqual(['Costs are 12'])
    expect(await trace(boss, deck, { draft })).toEqual(['current'])
    expect([await textsOf(mia, deck), await cellsIn(mia, model, 'Sheet1!B4')]).toEqual([['Costs are X'], [[10]]])
    const merged = good(await merges(boss, deck, draft))
    expect(merged).toMatchObject({ status: 'merged' })
    expect([await textsOf(mia, deck), await cellsIn(mia, model, 'Sheet1!B4'), await trace(mia, deck)]).toEqual([
      ['Costs are 12'],
      [[12]],
      ['current'],
    ])
    good(await boss.send('undo', { of: [idIn(merged, 'change')], changeId: boss.changeId() }))
    expect([await textsOf(mia, deck), await cellsIn(mia, model, 'Sheet1!B4')]).toEqual([['Costs are X'], [[10]]])
  })
  it('E14 includes conflict-free draft files and refuses to merge after another reviewed file changes', async () => {
    const { model, deck, draft } = await both('Reviewed together')
    const page = await boss.do('fetch', { id: deck, what: 'draft', draft })
    expect(page).toMatchObject({ alsoIn: [{ id: model, open: 0, revision: 1, fileRevision: 1 }] })
    await boss.edit(model, [set('D9', 77)])
    const reply = await boss.send('merge', {
      id: deck,
      draft,
      baseRevision: 1,
      review: page['review'],
      changeId: boss.changeId(),
    })
    expect(reply).toMatchObject({ refused: 'changed_since' })
    expect(await textsOf(boss, deck)).toEqual(['Costs are X'])
  })
  it('E14 shows the number that nobody has seen when somebody else worked in the model beside the draft', async () => {
    const { model, deck, draft } = await both('Beside')
    await mia.edit(model, [set('B3', 5)])
    expect(await merges(boss, deck, draft)).toMatchObject({ status: 'needs_review' })
    expect(await clashesIn(boss, deck, draft)).toMatchObject([
      {
        place: saying('Slide 1'),
        why: saying('comes from another file of the draft'),
        draft: { value: '12' },
        merged: { value: '17' },
      },
    ])
    expect([await textsOf(mia, deck), await cellsIn(mia, model, 'Sheet1!B2')]).toEqual([['Costs are X'], [[10]]])
    const hidden = await clashesIn(boss, model, draft)
    expect(hidden).toMatchObject([{ place: saying('B4'), draft: { value: 12 }, merged: { value: 17 } }])
    await boss.do('decide', { id: draft, decisions: hidden.map((c) => ({ item: c.item, choice: 'draft' })) })
    expect(await settles(boss, deck, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect([await textsOf(mia, deck), await cellsIn(mia, model, 'Sheet1!B2:B4'), await trace(mia, deck)]).toEqual([
      ['Costs are 17'],
      [[12], [5], [17]],
      ['current'],
    ])
  })
  it('E14 L03 says that a number has other labels beside it now, and writes the number of the merged model into the deck', async () => {
    const { model, deck, draft } = await both('Other labels')
    await mia.edit(model, [set('B3', 5)])
    await mia.edit(model, [set('B1', 'Cost in thousands')])
    expect(await merges(boss, deck, draft)).toMatchObject({ status: 'needs_review' })
    expect(await clashesIn(boss, deck, draft)).toMatchObject([
      { why: saying('other labels'), draft: { value: '12' }, merged: { value: '17' } },
    ])
    await boss.do('decide', {
      id: draft,
      decisions: (await clashesIn(boss, model, draft)).map((c) => ({ item: c.item, choice: 'draft' })),
    })
    expect(await settles(boss, deck, draft, eitherSide('draft'))).toMatchObject({ status: 'merged' })
    expect([await textsOf(mia, deck), await cellsIn(mia, model, 'Sheet1!B4'), await trace(mia, deck)]).toEqual([
      ['Costs are 17'],
      [[17]],
      ['current'],
    ])
  })
  const meetsTheDraft: ReadonlySet<string> = new Set([
    'the same input',
    'another input of the total',
    'the unit',
    'a row above the total',
  ])
  const changes: readonly (readonly [string, 'model' | 'deck', readonly Readonly<Record<string, unknown>>[]])[] = [
    ['nothing', 'model', []],
    ['the same input', 'model', [set('B2', 11)]],
    ['another input of the total', 'model', [set('B3', 5)]],
    ['the unit', 'model', [set('B1', 'Cost in thousands')]],
    ['a cell that nothing uses', 'model', [set('D9', 1)]],
    ['a row above the total', 'model', [{ edit: 'insertRows', before: 'Sheet1!3', values: [['Food', 7]] }]],
    ['another slide', 'deck', [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Budget' }]],
  ]
  it.each(changes)(
    'E14 writes no number into the deck that the reviewer has not seen, whatever somebody else changes during the review, after %s changed before it',
    async (early, where, edits) => {
      const ends = new Set<number>()
      for (const [late, lateWhere, lateEdits] of changes) {
        const says = `${early}, then ${late}`,
          its = await both(says),
          seen = new Set(['Costs are 12'])
        if (edits.length > 0) await mia.edit(its[where], edits)
        let reply = good(await merges(boss, its.deck, its.draft)),
          hasMoved = false,
          turns = 1
        for (; reply['status'] === 'needs_review' && turns < 8; turns++) {
          const clashes = [
            ...(await clashesIn(boss, its.deck, its.draft)),
            ...(await clashesIn(boss, its.model, its.draft)),
          ]
          for (const { merged } of clashes)
            if (merged !== undefined) seen.add(`Costs are ${String(Schema.decodeUnknownSync(Shown)(merged).value)}`)
          if (!hasMoved && lateEdits.length > 0) {
            await mia.edit(its[lateWhere], lateEdits)
            hasMoved = true
          }
          const open = clashes.filter((c) => c.choice === undefined)
          if (open.length > 0)
            await boss.do('decide', { id: its.draft, decisions: open.map((c) => ({ item: c.item, choice: 'draft' })) })
          reply = good(await merges(boss, its.deck, its.draft))
        }
        expect(reply, says).toMatchObject({ status: 'merged' })
        const [total] = (await cellsIn(boss, its.model, 'Sheet1!A1:B9')).filter(([name]) => name === 'Costs'),
          [shown] = await textsOf(boss, its.deck)
        expect(shown, says).toBe(`Costs are ${String(total?.[1])}`)
        expect([...seen], says).toContain(shown)
        expect(await trace(boss, its.deck), says).toEqual(['current'])
        ends.add(turns)
      }
      expect(ends.has(1)).toBe(!meetsTheDraft.has(early))
    },
    600_000,
  )
  it("E09 refuses files that show each other's numbers in a circle, and names them", async () => {
    const one = await modelIn('Round one', files.acme.shared),
      two = await modelIn('Round two', files.acme.shared),
      draft = idIn(
        await boss.edit(one, [{ edit: 'linkTo', at: 'Sheet1!C1', artifact: two, address: 'Sheet1!B4' }], {
          draft: 'new',
        }),
        'draft',
      )
    await boss.edit(two, [{ edit: 'linkTo', at: 'Sheet1!C1', artifact: one, address: 'Sheet1!B4' }], {
      draft,
      baseRevision: 0,
    })
    const refused = await merges(boss, one, draft)
    expect(refused).toMatchObject({ refused: 'unsupported', message: saying('Round one') })
    expect(refused).toMatchObject({ message: saying('Round two') })
    expect(await cellsIn(boss, one, 'Sheet1!B2')).toEqual([[10]])
  })
  it('E09 says no more than that there is another file to somebody who may open only one of them, and merges nothing for them', async () => {
    const { model, deck, draft } = await both('Hidden half', finance)
    await mia.edit(deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs were X' }])
    good(await boss.approve(await merges(boss, deck, draft)))
    expect(await textsOf(mia, deck, { draft })).toEqual(['Costs are 12'])
    await mia.do('decide', {
      id: draft,
      decisions: (await clashesIn(mia, deck, draft)).map((c) => ({ item: c.item, choice: 'draft' })),
    })
    const before = JSON.stringify(await mia.do('fetch', { id: deck, what: 'draft', draft })),
      agreed = good(await merges(mia, deck, draft)),
      after = JSON.stringify(await mia.do('fetch', { id: deck, what: 'draft', draft }))
    expect(before).toContain('another file that you cannot open')
    expect(after).toContain('mia agreed')
    expect(agreed).toMatchObject({ status: 'needs_review', notes: [saying('You agreed to your part')] })
    expect(agreed).not.toHaveProperty('change')
    for (const said of [before, after, JSON.stringify(agreed)])
      for (const secret of [model, 'Hidden half, model']) expect(said).not.toContain(secret)
    expect(await mia.send('fetch', { id: model, what: 'content', draft })).toMatchObject({ refused: 'not_found' })
    expect([await textsOf(mia, deck), await cellsIn(boss, model, 'Sheet1!B4')]).toEqual([['Costs were X'], [[10]]])
  })
  it('L10 shows the number of a draft early to nobody who was not named when it was sent', async () => {
    const { deck, draft } = await both('Early look', finance),
      sees = (who: Caller) => who.send('fetch', { id: deck, what: 'content', draft }),
      hidden = { refused: 'not_found' }
    await mia.edit(deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs were X' }])
    expect(await sees(mia)).toMatchObject(hidden)
    const asked = await merges(boss, deck, draft)
    expect(asked).toMatchObject({ status: 'waiting_for_approval', approvalUrl: anyText() })
    expect(await sees(mia)).toMatchObject(hidden)
    good(await boss.approve(asked))
    expect(await textsOf(mia, deck, { draft })).toEqual(['Costs are 12'])
    const late = await joins(files.office, files.acme, 'late')
    good(
      await boss.approve(
        await boss.send('share', {
          id: deck,
          change: { kind: 'give', to: whomOf(files.acme, 'late'), role: 'editor' },
          changeId: boss.changeId(),
        }),
      ),
    )
    expect(await textsOf(late, deck)).toEqual(['Costs were X'])
    for (const what of ['content', 'draft', 'trace'])
      expect(await late.send('fetch', { id: deck, what, draft })).toMatchObject(hidden)
    expect(await late.send('download', { id: deck, format: 'office', draft })).toMatchObject(hidden)
    good(
      await boss.tryEdit(
        deck,
        [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs are secret', linksMayGo: true }],
        { draft, baseRevision: 1 },
      ),
    )
    expect(await sees(mia)).toMatchObject(hidden)
    good(await boss.send('merge', { id: deck, draft, baseRevision: 1, close: true, changeId: boss.changeId() }))
    for (const who of [mia, late]) expect(await sees(who)).toMatchObject(hidden)
  })
  it("L10 asks an agent's person before a draft with a hidden number is sent", async () => {
    const { deck, draft } = await both('From an agent', finance),
      agent = await agentOf(boss)
    await mia.edit(deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs were X' }])
    expect(await merges(agent, deck, draft)).toMatchObject({ status: 'waiting_for_approval' })
    expect(await mia.send('fetch', { id: deck, what: 'draft', draft })).toMatchObject({ refused: 'not_found' })
  })

  describe('with two people who may each edit only one of the files', () => {
    let anna: Caller
    const shares = async (id: string, name: string, role?: string): Promise<void> => {
      const who = whomOf(files.acme, name),
        asked = await boss.send('share', {
          id,
          change: role === undefined ? { kind: 'remove', from: who } : { kind: 'give', to: who, role },
          changeId: boss.changeId(),
        })
      good('status' in asked && asked['status'] === 'waiting_for_approval' ? await boss.approve(asked) : asked)
    }
    beforeAll(async () => {
      anna = await joins(files.office, files.acme, 'anna')
    })
    const sent = async (title: string) => {
      const its = await both(title, finance)
      await shares(its.model, 'anna', 'editor')
      await mia.edit(its.deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs were X' }])
      good(await boss.approve(await merges(boss, its.deck, its.draft)))
      await mia.do('decide', {
        id: its.draft,
        decisions: (await clashesIn(mia, its.deck, its.draft)).map((c) => ({ item: c.item, choice: 'draft' })),
      })
      return its
    }
    const nothingWentIn = async ({ model, deck }: { readonly model: string; readonly deck: string }): Promise<void> => {
      expect([await textsOf(boss, deck), await cellsIn(boss, model, 'Sheet1!B2')]).toEqual([['Costs were X'], [[10]]])
    }
    const whoDid = async (id: string) =>
      listIn(await boss.do('fetch', { id, what: 'history' }), 'changes', giving({ by: Schema.String }))[0]?.by
    const waits = { status: 'needs_review', notes: [saying('You agreed to your part')] }

    it.each(['anna', 'mia'])(
      'E09 saves both files when the second of them agrees, here %s, and shows neither the other file',
      async (last) => {
        const its = await sent(`Last is ${last}`),
          { model, deck, draft } = its,
          [first, second] =
            last === 'anna'
              ? [
                  { who: mia, file: deck },
                  { who: anna, file: model },
                ]
              : [
                  { who: anna, file: model },
                  { who: mia, file: deck },
                ]
        expect(good(await merges(first.who, first.file, draft))).toMatchObject(waits)
        await nothingWentIn(its)
        const merged = good(await merges(second.who, second.file, draft)),
          said = JSON.stringify(merged)
        expect(merged).toMatchObject({ status: 'merged' })
        expect(said).not.toContain(first.file)
        expect(said).not.toContain(first.file === deck ? ', deck' : ', model')
        expect([await textsOf(mia, deck), await cellsIn(anna, model, 'Sheet1!B4'), await trace(boss, deck)]).toEqual([
          ['Costs are 12'],
          [[12]],
          ['current'],
        ])
        expect([await whoDid(deck), await whoDid(model)]).toEqual(['mia', 'anna'])
        expect(await anna.send('fetch', { id: deck, what: 'content' })).toMatchObject({ refused: 'not_found' })
        expect(await mia.send('fetch', { id: model, what: 'content' })).toMatchObject({ refused: 'not_found' })
      },
    )
    it('E09 saves nothing when the one who agreed first may not edit the file any more', async () => {
      const its = await sent('Role lost')
      good(await merges(anna, its.model, its.draft))
      await shares(its.model, 'anna', 'viewer')
      expect(good(await merges(mia, its.deck, its.draft))).toMatchObject(waits)
      await nothingWentIn(its)
      expect(await merges(anna, its.model, its.draft)).toMatchObject({ refused: 'not_found' })
    })
    it('E14 forgets who agreed when the author changes the draft, and when the number is another one by then', async () => {
      const its = await sent('Moves on'),
        { model, deck, draft } = its
      good(await merges(mia, deck, draft))
      await boss.edit(model, [set('B3', 5)])
      const asked = good(await merges(anna, model, draft))
      expect(asked).toMatchObject({ status: 'needs_review' })
      expect(asked).not.toHaveProperty('notes')
      await nothingWentIn(its)
      const [number] = (await clashesIn(mia, deck, draft)).filter((c) => c.why.includes('another file of the draft'))
      expect(number).toMatchObject({ draft: { value: '12' } })
      expect(number).not.toHaveProperty('merged')
      expect(JSON.stringify({ ...number, item: undefined })).not.toContain('17')
      expect(
        await mia.send('decide', {
          id: draft,
          decisions: [{ item: number?.item ?? '', choice: 'draft' }],
          changeId: mia.changeId(),
        }),
      ).toMatchObject({ refused: 'not_allowed' })
      expect(JSON.stringify(await mia.do('fetch', { id: deck, what: 'draft', draft }))).not.toContain('mia agreed')
      good(await boss.tryEdit(model, [set('B2', 13)], { draft, baseRevision: 1 }))
      expect(await merges(mia, deck, draft)).toMatchObject({ refused: 'not_found' })
      await nothingWentIn(its)
    })
    it('E09 lets others finish a draft whose author may not edit one of its files any more', async () => {
      const model = await modelIn('Author left, model', finance),
        deck = await deckIn('Author left, deck')
      await shares(model, 'mia', 'editor')
      const draft = idIn(await mia.edit(model, [set('B2', 12)], { draft: 'new' }), 'draft')
      await mia.edit(deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs went up' }], {
        draft,
        baseRevision: 0,
      })
      await shares(model, 'mia')
      expect(await boss.send('fetch', { id: model, what: 'draft', draft })).toMatchObject({ refused: 'not_found' })
      expect(good(await merges(mia, deck, draft))).toMatchObject(waits)
      expect(await textsOf(boss, deck)).toEqual(['Costs are X'])
      expect(good(await merges(boss, model, draft))).toMatchObject({ status: 'merged' })
      expect([await textsOf(mia, deck), await cellsIn(boss, model, 'Sheet1!B4')]).toEqual([['Costs went up'], [[12]]])
    })
    it('T16 does not let an agent agree to a part', async () => {
      const its = await sent('By an agent')
      expect(await merges(await agentOf(mia), its.deck, its.draft)).toMatchObject({
        refused: 'not_allowed',
        message: saying('a person agrees'),
      })
      await nothingWentIn(its)
    })
  })
})
