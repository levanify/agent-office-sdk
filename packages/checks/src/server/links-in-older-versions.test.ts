import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { openFiles, sheetWith, textsOf, type Files } from './changed-in-office.ts'
import { idIn, listIn, numberIn, type Caller } from './test-office.ts'

const Step = giving({
    place: Schema.String,
    from: Schema.String,
    value: Schema.optional(Schema.String),
    state: Schema.optional(Schema.String),
    now: Schema.optional(Schema.String),
  }),
  Stale = giving({ state: Schema.String, now: Schema.optional(Schema.String) })

describe('where the numbers of an older version came from', () => {
  let files: Files, boss: Caller
  beforeAll(async () => {
    files = await openFiles()
    boss = files.boss
  }, 400_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  it('L08 U05 compares an older version with its source as it was then, and not as it is today', async () => {
    const model = await sheetWith(
        boss,
        'Model',
        [
          ['Revenue', 120],
          ['Tax', 20],
        ],
        files.acme.shared,
      ),
      deck = idIn(await boss.do('create', { type: 'deck', title: 'Deck', in: files.acme.shared })),
      title = 'Slide 1/Title 1'
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue REV' },
      { edit: 'linkTo', at: title, part: { find: 'REV' }, artifact: model, address: 'Sheet1!B1' },
    ])
    const linked = numberIn(await boss.read(deck)),
      trace = async (revision?: number) =>
        listIn(
          await boss.do('fetch', {
            id: deck,
            what: 'trace',
            only: 'linked',
            ...(revision === undefined ? {} : { revision }),
          }),
          'sources',
          Step,
        )
    await boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[130]] }])
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Another one' }])
    const waited = numberIn(await boss.read(deck))
    await boss.edit(deck, [{ edit: 'updateLinks', links: 'all' }])
    await boss.edit(model, [{ edit: 'deleteRows', rows: 'Sheet1!1:1' }])
    expect(await trace()).toMatchObject([{ state: 'gone' }])
    expect(await trace(linked)).toMatchObject([{ state: 'current', value: '120' }])
    expect((await trace(linked))[0]).not.toHaveProperty('now')
    expect(await trace(waited)).toMatchObject([{ state: 'changed', value: '120', now: '130' }])
    expect((await textsOf(boss, deck, { revision: linked })).join(' ')).toBe('Revenue 120')
    expect(listIn(await boss.read(deck, { revision: waited }), 'notCurrent', Stale)).toMatchObject([
      { state: 'changed', now: '130' },
    ])
    expect((await textsOf(boss, deck)).join(' ')).toContain('Revenue [number missing]')
  }, 400_000)
  it('L06 L09 keeps the words of a cited web page with the day, and says when there are none', async () => {
    const model = await sheetWith(
        boss,
        'Cites',
        [
          ['Revenue', 120],
          ['Tax', 20],
        ],
        files.acme.shared,
      ),
      web = 'http://127.0.0.1:9/never-opened'
    await boss.edit(model, [
      { edit: 'citeSource', at: 'Sheet1!B1', web, quote: 'Revenue was 120 in 2025' },
      { edit: 'citeSource', at: 'Sheet1!B2', web },
    ])
    const cited = listIn(await boss.do('fetch', { id: model, what: 'trace', only: 'cited' }), 'sources', Step).map(
        (s) => s.from,
      ),
      day = new Date().toISOString().slice(0, 10)
    expect(cited).toEqual([
      `A source, ${web} as cited on ${day}, "Revenue was 120 in 2025"`,
      `A source, ${web} as cited on ${day}, without a copy of its words`,
    ])
  }, 400_000)
})
