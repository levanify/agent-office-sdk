import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import {
  eitherSide,
  inOffice,
  given,
  openFiles,
  sendBack,
  settles,
  sheetWith,
  textsOf,
  type Files,
} from './changed-in-office.ts'
import { agentOf, good, idIn, listIn, numberIn, type Caller } from './test-office.ts'

const Step = giving({ state: Schema.String })
const rows = [
    ['Region', 'Revenue'],
    ['North', 120],
    ['East', 100],
    ['South', 80],
  ],
  title = 'Slide 1/Title 1',
  asLinked = 'North 120'

describe('a linked number after its model came back, was merged, restored or copied', () => {
  let files: Files, boss: Caller, into: string
  beforeAll(async () => {
    files = await openFiles()
    boss = files.boss
    into = files.acme.shared
  }, 200_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  async function pair() {
    const model = await sheetWith(boss, 'Model', rows, into),
      deck = idIn(await boss.do('create', { type: 'deck', title: 'Deck', in: into }))
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'North REV' },
      { edit: 'linkTo', at: title, part: { find: 'REV' }, artifact: model, address: 'Sheet1!B2' },
    ])
    const states = async () =>
      listIn(await boss.do('fetch', { id: deck, what: 'trace', only: 'linked' }), 'sources', Step).map((s) => s.state)
    const updated = async (): Promise<string> => {
      await boss.tryEdit(deck, [{ edit: 'updateLinks', links: 'all' }])
      return (await textsOf(boss, deck)).join(' ')
    }
    return { model, deck, states, updated }
  }
  const swapped = (bytes: Uint8Array): Uint8Array =>
    inOffice(bytes, (text, path) =>
      path.endsWith('sheet1.xml')
        ? text.replace(
            /(<row r="2"[^>]*>)(.*?)(<\/row>)(.*?)(<row r="4"[^>]*>)(.*?)(<\/row>)/s,
            (_all, a: string, north: string, b: string, between: string, c: string, south: string, d: string) =>
              `${a}${south.replaceAll(/r="([A-Z])4"/g, 'r="$12"')}${b}${between}${c}${north.replaceAll(/r="([A-Z])2"/g, 'r="$14"')}${d}`,
          )
        : text,
    )

  it('L02 F10 never takes the number of another row after the model was sorted in Excel and sent back', async () => {
    const { model, updated, states } = await pair(),
      reply = good(await sendBack(boss, 'xlsx', swapped(await given(boss, model))))
    await settles(boss, model, idIn(reply, 'draft'), eitherSide('draft'))
    expect((await boss.read(model, { place: 'Sheet1!A2:B2' }))['cells']).toMatchObject([
      [{ value: 'South' }, { value: 80 }],
    ])
    expect(await updated()).toBe(asLinked)
    expect(await states()).not.toEqual(['not_checked_yet'])
  }, 120_000)
  it('L02 M03 follows the number when a draft that sorts the model is merged', async () => {
    const { model, updated, states } = await pair(),
      drafted = good(
        await boss.tryEdit(model, [{ edit: 'sort', range: 'Sheet1!A1:B4', by: [{ column: 'Revenue' }] }], {
          draft: 'new',
        }),
      ),
      draft = idIn(drafted, 'draft')
    await boss.edit(model, [{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }])
    expect(await updated()).toBe(asLinked)
    await settles(boss, model, draft, eitherSide('draft'))
    expect(await updated()).toBe(asLinked)
    expect(await states()).toEqual(['current'])
    await boss.edit(model, [{ edit: 'sort', range: 'Sheet1!A1:B4', by: [{ column: 'Region' }] }])
    expect(await updated()).toBe(asLinked)
  }, 120_000)
  it('L02 U05 follows the number when the model goes back to an older version', async () => {
    const { model, updated, states } = await pair(),
      before = numberIn(await boss.read(model))
    await boss.edit(model, [{ edit: 'sort', range: 'Sheet1!A1:B4', by: [{ column: 'Revenue' }] }])
    expect(await updated()).toBe(asLinked)
    good(
      await boss.send('restore', {
        id: model,
        revision: before,
        baseRevision: numberIn(await boss.read(model)),
        changeId: boss.changeId(),
      }),
    )
    expect(await updated()).toBe(asLinked)
    expect(await states()).toEqual(['current'])
  }, 120_000)
  it('L02 says that the number is gone when its sheet is replaced by a copy', async () => {
    const { model, updated, states } = await pair()
    await boss.edit(model, [{ edit: 'copySheet', sheet: 'Sheet1', name: 'Again' }])
    expect(await states()).toEqual(['current'])
    await boss.edit(model, [
      { edit: 'deleteSheet', sheet: 'Sheet1' },
      { edit: 'renameSheet', sheet: 'Again', name: 'Sheet1' },
    ])
    expect(await states()).toEqual(['gone'])
    expect(await updated()).toBe('North [number missing]')
  }, 120_000)
  it('L07 T16 asks again when another number came to stand behind the same words since a person was asked', async () => {
    const model = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Private model' })),
      deck = idIn(await boss.do('create', { type: 'deck', title: 'For all', in: into })),
      agent = await agentOf(boss)
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'North REV' }])
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!A1', values: rows }])
    const links = [{ edit: 'linkTo', at: title, part: { find: 'REV' }, artifact: model, address: 'Sheet1!B2' }],
      asked = await agent.tryEdit(deck, links)
    expect(asked).toMatchObject({ status: 'waiting_for_approval' })
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B2', values: [['=60*2']] }])
    expect(await boss.approve(asked)).toMatchObject({ refused: 'changed_since' })
    expect((await textsOf(boss, deck)).join(' ')).toBe('North REV')
  }, 120_000)
})
