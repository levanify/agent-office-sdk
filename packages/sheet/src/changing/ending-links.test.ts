import { Schema } from 'effect'
import type { RawEdit } from '@office/core'
import { Link } from '@office/draw'
import { describe, expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { richWorkbook } from './rich-workbook.ts'

function linked(state: Link['state'], value: number | null, artifact = 'a_gone'): OpenSheet {
  const book = richWorkbook(),
    [link] = book.margin.links
  if (link === undefined) throw new Error('The workbook has a link')
  book.margin.putLink(link.id, Schema.decodeUnknownSync(Link)({ ...link, artifact, state, value }))
  return openSheet(calculated(book))
}
const ask = (file: OpenSheet, edit: RawEdit): ReturnType<OpenSheet['request']> =>
  file.request([edit], contextOf(), atNine)
const unsure = (file: OpenSheet): readonly (string | undefined)[] =>
  file.reader.margin.sources.flatMap((s) =>
    s.note === 'Typed from an unconfirmed result' ? [file.reader.addressOf(s.at)] : [],
  )

describe('ending the link of a number in a spreadsheet', () => {
  it('L01 cuts a current link without a question or a note', () => {
    const file = linked('current', 40)
    done(ask(file, { edit: 'removeLink', at: 'l_1' }))
    expect([file.reader.margin.links, unsure(file)]).toEqual([[], []])
  })
  it('L01 refuses to cut a link whose number is missing, even when somebody agreed to an old one', () => {
    for (const file of [linked('current', null), linked('gone', 40)])
      expect(ask(file, { edit: 'removeLink', at: 'l_1', oldIsFine: true })).toMatchObject({
        refusal: { refused: 'missing_number' },
      })
  })
  it.each([
    ['changed', 'a_gone'],
    ['not_checked_yet', 'a_gone'],
    ['current', 'a_old'],
    ['current', 'a_1'],
  ] as const)(
    'L01 asks before a number that is %s in %s stays, and notes that it was not confirmed',
    (state, artifact) => {
      const file = linked(state, 40, artifact),
        before = file.reader.margin.links
      expect(ask(file, { edit: 'removeLink', at: 'l_1' })).toMatchObject({ refusal: { refused: 'unconfirmed' } })
      const cut = done(ask(file, { edit: 'removeLink', at: 'l_1', oldIsFine: true }))
      expect(file.reader.margin.links).toEqual([])
      expect(unsure(file)).toEqual(before.map((l) => file.reader.addressOf(l.at)))
      done(file.accept(cut.undo, atNine, {}, 'undo'))
      expect([file.reader.margin.links, unsure(file)]).toEqual([before, []])
    },
  )
  it.each(['file:///C:/plans.xlsx', 'javascript:alert(1)', '\\\\server\\plans.xlsx', 'https:plans'])(
    'S01 refuses a link to %s',
    (to) => {
      expect(ask(linked('current', 40), { edit: 'setHyperlink', at: 'Revenue!A8', to })).toMatchObject({
        refusal: { refused: 'invalid' },
      })
    },
  )
  it('S01 links to a telephone number', () => {
    const file = linked('current', 40)
    done(ask(file, { edit: 'setHyperlink', at: 'Revenue!A8', to: 'tel:+6561234567' }))
    expect(file.reader.sheetNamed('Revenue')?.parts.links.map((l) => l.to)).toContain('tel:+6561234567')
  })
})
