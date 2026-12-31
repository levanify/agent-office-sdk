import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { FromServer } from '@office/core'
import { randomUUID } from 'node:crypto'
import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { LivePerson, overTheWire } from '../server/live-person.ts'
import { keyFrom } from '@office/server'
import { Browser } from '../server/browser.ts'
import { good, headersOf, idIn, numberIn, principalOf, type Caller } from '../server/test-office.ts'
import { takesFrom } from './marked-files.ts'
import { words } from './marked-words.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'
import { crowd, type Crowd } from './people-at-the-door.ts'

describe('the live line of a file that somebody may not open', () => {
  let its: RealOffice, all: Crowd
  beforeAll(async () => {
    its = await realOffice()
    all = await crowd(its)
  }, 120_000)
  afterAll(async () => {
    await its.close()
  })
  const ticketFor = async (key: string): Promise<string> => {
    const page = await new Browser(its.origin).post('/v1/ticket', {}, headersOf(key)),
      got = readAs(Schema.Struct({ ticket: Schema.String }), page.json)
    return Result.isSuccess(got) ? got.success.ticket : 'none'
  }
  const dials = async (key: string, artifact: string, draft?: string): Promise<LivePerson> => {
    const live = new LivePerson((hear) => overTheWire(`${its.origin.replace('http', 'ws')}/live`, hear))
    live.say({ kind: 'hello', id: artifact, ticket: await ticketFor(key), ...(draft === undefined ? {} : { draft }) })
    return live
  }
  const first = async (live: LivePerson): Promise<FromServer> =>
    Promise.race([live.next('welcome'), live.next('closed')])
  const settle = async (who: Caller, id: string): Promise<void> => {
    await who.read(id)
  }

  it('P04 says the same to an outsider about a real file and about none, and lets an agent in only where its person is let in', async () => {
    const {
        files: { all: ids, draft, book },
        outsiders,
        mcp,
      } = all,
      none = `a_${'z'.repeat(22)}`
    for (const { who } of outsiders)
      for (const id of ids) {
        const there = await first(await dials(who?.key ?? keyFrom({}), id)),
          not = await first(await dials(who?.key ?? keyFrom({}), none))
        expect(there).toEqual(not)
        expect(there).toEqual({ kind: 'closed', why: 'no_access' })
        expect(await first(await dials(who?.key ?? keyFrom({}), id, draft))).toEqual(there)
      }
    for (const [name, key] of Object.entries(mcp))
      expect([name, await first(await dials(key, book))]).toMatchObject([
        name,
        { kind: name === 'vic' || name === 'edi' ? 'welcome' : 'closed' },
      ])
  }, 60_000)
  it('G01 opens a draft over the live line only for those who may read it, and lets only its author change it', async () => {
    const {
        files: { book, draft, sheet },
        people: { vic, com, edi },
        acme: { boss },
      } = all,
      look = await boss.read(book)
    const own = idIn(
      good(
        await boss.send('edit', {
          id: book,
          draft: 'new',
          changeId: boss.changeId(),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: numberIn(look),
          edits: [{ edit: 'setCells', at: `${sheet}!A20`, values: [['mine']] }],
        }),
      ),
      'draft',
    )
    for (const who of [vic, com, edi])
      expect(await first(await dials(who.key, book, own))).toEqual({ kind: 'closed', why: 'no_access' })
    for (const who of [vic, com])
      expect(await first(await dials(who.key, book, draft))).toEqual({ kind: 'closed', why: 'no_access' })
    expect(await first(await dials(boss.key, book, own))).toMatchObject({ kind: 'welcome' })
    const reads = await dials(edi.key, book, draft),
      { revision } = await reads.next('welcome')
    reads.say({ kind: 'change', turn: 1, baseRevision: revision, changeId: `g1-${randomUUID()}`, edits: [] })
    expect(await reads.next('refused')).toMatchObject({ turn: 1, refused: 'not_allowed' })
  }, 60_000)
  it('P11 sends a viewer and a commenter nothing of what only editors see, also not what a change says about itself', async () => {
    const {
      files: { book, deck, sheet },
      people: { vic, com, edi },
      acme: { boss },
    } = all
    for (const [id, edits] of [
      [
        book,
        [
          [{ edit: 'setNote', cell: `${sheet}!B4`, text: `${words.note.word} 2` }],
          [{ edit: 'setCells', at: `${sheet}!A14`, values: [['open words']] }],
          [{ edit: 'addComment', at: `${sheet}!B2`, text: words.bookComment.word }],
        ],
      ],
      [
        deck,
        [
          [{ edit: 'setNotes', slide: 'Slide 1', text: `${words.speaker.word} 2` }],
          [{ edit: 'setText', at: 'Slide 2/Title 1', text: 'open words' }],
        ],
      ],
    ] as const) {
      const [viewer, commenter, editor] = [await dials(vic.key, id), await dials(com.key, id), await dials(edi.key, id)]
      for (const live of [viewer, commenter, editor]) await live.next('welcome')
      for (const e of edits) await boss.edit(id, e)
      await settle(boss, id)
      await expect.poll(() => JSON.stringify(editor.heard)).toContain('open words')
      await expect.poll(() => JSON.stringify(viewer.heard)).toContain('open words')
      const [v, c] = [JSON.stringify(viewer.heard), JSON.stringify(commenter.heard)]
      for (const word of [words.note.word, words.speaker.word, 'setNote', words.bookComment.word])
        expect([id === book, word, v.includes(word)]).toEqual([id === book, word, false])
      for (const word of [words.note.word, words.speaker.word, 'setNote'])
        expect([word, c.includes(word)]).toEqual([word, false])
      for (const live of [viewer, commenter, editor]) live.leave()
    }
  }, 60_000)
  it('P03 ends an open line in the moment that access ends, and sends not one change after it', async () => {
    const {
        files: { report },
        people: { edi },
        acme: { boss },
      } = all,
      live = await dials(edi.key, report)
    await live.next('welcome')
    await takesFrom(boss, report, await principalOf(edi))
    await boss.edit(report, [{ edit: 'setText', at: 'paragraph 3', text: 'after the end' }])
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    expect(JSON.stringify(live.heard)).not.toContain('after the end')
  }, 60_000)
})
