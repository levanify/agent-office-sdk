import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import {
  clashesIn,
  eitherSide,
  given,
  inOffice,
  merges,
  openFiles,
  sendBack,
  settles,
  textsOf,
  type Files,
} from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, listIn, saying } from './test-office.ts'

const Entry = giving({ id: Schema.String, by: Schema.String, decisions: Schema.optional(Schema.Array(Schema.Unknown)) })
const reworded = (from: string, to: string) => (text: string, path: string) =>
  path === 'word/document.xml' ? text.replace(from, to) : text

describe('two returned review copies', () => {
  let files: Files
  beforeAll(async () => {
    files = await openFiles()
  }, 60_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)

  it('E11 F11 reconciles two returned Word copies with overlapping edits and keeps each decision [cap:DO-62]', async () => {
    const { origin, boss, mia, acme } = files,
      http = overHttp(await agentOf(mia), origin).caller,
      mcp = overMcp(await agentOf(boss), origin)
    for (const side of ['main', 'draft'] as const) {
      const id = idIn(await boss.do('create', { type: 'document', title: `Terms ${side}`, in: acme.shared })),
        paragraphs = ['Opening terms', 'Payment in 30 days', 'Closing terms'].map((paragraph) => ({ paragraph }))
      await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: paragraphs }])
      const base = await given(boss, id),
        one = inOffice(base, (text, path) =>
          reworded('30 days', '45 days')(reworded('Opening terms', 'Opening terms agreed')(text, path), path),
        ),
        two = inOffice(base, (text, path) =>
          reworded('30 days', '60 days')(reworded('Closing terms', 'Closing terms agreed')(text, path), path),
        ),
        first = idIn(good(await sendBack(http, 'docx', one)), 'draft'),
        second = idIn(good(await sendBack(mcp, 'docx', two)), 'draft')
      expect(await textsOf(boss, id)).toEqual(paragraphs.map((p) => p.paragraph))
      expect(good(await merges(http, id, first))).toMatchObject({ status: 'merged' })
      expect(good(await merges(mcp, id, second))).toMatchObject({ status: 'needs_review' })
      const open = (await clashesIn(mcp, id, second)).filter((c) => c.choice === undefined)
      expect(open).toMatchObject([
        {
          place: 'paragraph 2',
          before: { value: 'Payment in 30 days' },
          main: { value: 'Payment in 45 days' },
          draft: { value: 'Payment in 60 days' },
          changedBy: 'mia',
        },
      ])
      const merged = await settles(boss, id, second, eitherSide(side))
      expect(merged).toMatchObject({ status: 'merged' })
      expect(await textsOf(mia, id)).toEqual([
        'Opening terms agreed',
        side === 'main' ? 'Payment in 45 days' : 'Payment in 60 days',
        'Closing terms agreed',
      ])
      const [last, before] = listIn(await boss.do('fetch', { id, what: 'history' }), 'changes', Entry)
      expect(last).toMatchObject({ by: 'boss', via: 'merge', says: saying('Came back from Word') })
      expect(last?.decisions).toMatchObject([{ place: 'paragraph 2', choice: side, by: 'boss' }])
      expect(before).toMatchObject({ by: 'mia', via: 'merge', says: saying('Came back from Word') })
      const kept = await clashesIn(boss, id, second)
      expect(kept).toMatchObject([{ choice: side, draft: { value: 'Payment in 60 days' } }])
    }
  })
})
