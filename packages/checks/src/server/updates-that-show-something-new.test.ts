import { readFile } from 'node:fs/promises'
import { giving, isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { decks, picturePainter, spreadsheets, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import {
  everybodyIn,
  agentOf,
  company,
  whomOf,
  good,
  holding,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Text = giving({ text: Schema.String }),
  all = { edit: 'updateLinks', links: 'all' }
describe('an update of linked numbers that would show people something new', () => {
  let place: Place,
    office: Office,
    acme: Company,
    boss: Caller,
    mia: Caller,
    agent: Caller,
    finance: string,
    model: string,
    deck: string,
    count = 0
  beforeAll(async () => {
    place = await makePlace()
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    office = openOffice(place, {
      types: [spreadsheets(fonts), decks(fonts)],
      painter: await picturePainter(fontFolder),
    })
    acme = await company(office, 'acme')
    boss = acme.boss
    mia = await joins(office, acme, 'mia', 'editor')
    await joins(office, acme, 'vic', 'viewer')
    agent = await agentOf(boss)
    finance = good(await office.settings.addWorkspace(boss.key, 'Finance', 'UTC')).id
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const texts = async (who: Caller, more: Readonly<Record<string, unknown>> = {}): Promise<readonly string[]> =>
    listIn(await who.read(deck, more), 'text', Text).map((t) => t.text)
  const says = async (number: number): Promise<void> => {
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[number]] }])
  }
  const page = async (asked: Reply | Refusal): Promise<string> =>
    JSON.stringify(await office.settings.approval(boss.key, idIn(good(asked), 'approvalUrl').split('/').at(-1) ?? ''))
  const shares = async (id: string, change: object): Promise<Reply> =>
    good(await boss.approve(await boss.send('share', { id, change, changeId: boss.changeId() })))
  beforeEach(async () => {
    const name = `Deck ${++count}`
    model = idIn(await boss.do('create', { type: 'spreadsheet', title: `Model ${count}`, in: finance }))
    await boss.edit(model, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Revenue', 1201],
          ['Profit', 77],
        ],
      },
    ])
    deck = idIn(await boss.do('create', { type: 'deck', title: name, in: acme.shared }))
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue was X' }])
    good(
      await boss.approve(
        await boss.edit(deck, [
          { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'X' }, artifact: model, address: 'Sheet1!B1' },
        ]),
      ),
    )
    expect(await texts(mia)).toEqual(['Revenue was 1201'])
  })

  it('L10 waits for a person when a published figure became a forecast, and tells the old number, the new one and who will read it', async () => {
    await says(1499)
    for (const who of [agent, boss]) {
      const asked = await who.tryEdit(deck, [all])
      expect(asked).toMatchObject({ status: 'waiting_for_approval' })
      expect(JSON.stringify(asked)).not.toContain('"done"')
      for (const part of ['1201', '1499', 'mia', 'vic', `Model ${count}`]) expect(await page(asked)).toContain(part)
      expect(await texts(mia)).toEqual(['Revenue was 1201'])
    }
    good(await boss.approve(await agent.tryEdit(deck, [all])))
    expect(await texts(mia)).toEqual(['Revenue was 1499'])
  })
  it('L10 shows nothing when the number changes while the person looks at it', async () => {
    await says(1499)
    const asked = await agent.tryEdit(deck, [all])
    await says(1650)
    expect(await boss.approve(asked)).toMatchObject({ refused: 'changed_since' })
    expect(await texts(mia)).toEqual(['Revenue was 1201'])
  })
  it.each(['a person', 'everybody'])(
    'L10 shows nothing when %s may read the deck who could not when the question was asked',
    async (whom) => {
      const name = `new${count}`
      await joins(office, acme, name)
      await says(1499)
      const asked = await agent.tryEdit(deck, [all])
      expect(await page(asked)).not.toContain(name)
      await shares(deck, {
        kind: 'give',
        to: whom === 'everybody' ? everybodyIn(acme) : whomOf(acme, name),
        role: 'viewer',
      })
      expect(await boss.approve(asked)).toMatchObject({ refused: 'changed_since' })
      expect(await texts(mia)).toEqual(['Revenue was 1201'])
      expect(await page(await agent.tryEdit(deck, [all]))).toContain(name)
    },
  )
  it('L10 updates all that the person may open, says what it left, and refuses a named number that they may not open', async () => {
    const open = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Open numbers', in: acme.shared }))
    await boss.edit(open, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[5]] }])
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Staff is Y' }])
    await boss.edit(deck, [
      { edit: 'linkTo', at: 'Slide 2/Title 1', part: { find: 'Y' }, artifact: open, address: 'Sheet1!A1' },
    ])
    await says(1499)
    await boss.edit(open, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[6]] }])
    const named = await mia.tryEdit(deck, [{ edit: 'updateLinks', links: ['Slide 1/Title 1'] }])
    expect(isRefusal(named)).toBe(true)
    const done = await mia.edit(deck, [all])
    expect(done).toMatchObject({ status: 'done' })
    expect(JSON.stringify([named, done])).not.toMatch(new RegExp(`1499|Model ${count}`))
    expect(done['notes']).toEqual(expect.arrayContaining([saying('Slide 1')]))
    expect(await texts(mia)).toEqual(['Revenue was 1201', 'Staff is 6'])
  })
  it('L10 asks before another editor of the deck can open a draft with the new number', async () => {
    await says(1499)
    const look = await agent.do('fetch', { id: deck, what: 'outline' }),
      started = await agent.edit(deck, [all], { draft: 'new' }),
      draft = idIn(started, 'draft')
    expect(started).toMatchObject({ status: 'done' })
    expect(await mia.send('fetch', { id: deck, what: 'content', draft })).toMatchObject({ refused: 'not_found' })
    await mia.edit(deck, [{ edit: 'removeLink', at: 'Slide 1/Title 1' }])
    const asked = await agent.send('merge', {
      id: deck,
      draft,
      baseRevision: numberIn(look) + 1,
      changeId: agent.changeId(),
    })
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    expect(await page(asked)).toContain('1499')
    expect(await mia.send('fetch', { id: deck, what: 'content', draft })).toMatchObject({ refused: 'not_found' })
    expect(await mia.send('fetch', { id: deck, what: 'draft', draft })).toMatchObject({ refused: 'not_found' })
    good(await boss.approve(asked))
    expect(await texts(mia, { draft })).toEqual(['Revenue was 1499'])
    expect(await texts(mia)).toEqual(['Revenue was 1201'])
  })
  it('L10 asks nobody when everybody who reads the deck may open the source', async () => {
    await shares(model, { kind: 'give', to: everybodyIn(acme), role: 'viewer' })
    await says(1499)
    expect(await agent.edit(deck, [all])).toMatchObject({ status: 'done', changes: holding({}) })
    expect(await texts(mia)).toEqual(['Revenue was 1499'])
  })
})
