import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { done, host } from '../layout/section-widths.cases.ts'
import * as api from '../public.ts'
import { everyEntry } from '../read/content.ts'

type Edits = readonly api.DocumentEdit[]
const paragraphs = (...texts: readonly string[]): api.DocumentEdit => ({
    edit: 'insertBlocks',
    where: 'end',
    blocks: texts.map((paragraph) => ({ paragraph })),
  }),
  table = (...rows: readonly (readonly string[])[]): api.DocumentEdit => ({
    edit: 'addTable',
    where: 'end',
    content: rows.map((row) => [...row]),
    headingRows: 1,
    totalRow: false,
  })
const written = (...edits: Edits): Uint8Array => {
  const file = api.documents.create('Plan', host)
  done(file.edit(edits))
  return done(file.save())
}
const textOf = (snapshot: Uint8Array): readonly string[] =>
  [...everyEntry(api.openSnapshot(snapshot))].map(({ text }) => text)
const settled = (snapshot: Uint8Array, accept: boolean): readonly string[] => {
  const file = api.documents.open(snapshot, host)
  done(file.edit([{ edit: 'reviewChanges', changes: 'all', accept }]))
  return textOf(done(file.save()))
}
const tracked = (left: Uint8Array, right: Uint8Array) => {
  expect(Object.keys(api.documents)).toContain('trackComparison')
  const made = api.documents.trackComparison(left, right, host)
  expect(settled(made.snapshot, true)).toEqual(textOf(right))
  expect(settled(made.snapshot, false)).toEqual(textOf(left))
  const { bytes } = done(api.documents.open(made.snapshot, host).exportOffice())
  return { ...made, xml: OfficePackage.open(bytes).text('word/document.xml') ?? '' }
}
const opening = 'Revenue grew strongly across every region this year.',
  costs = 'Costs stayed below the annual budget.',
  outlook = 'The board expects demand to recover during spring.'

it('W01 tracks changed words, added, removed and moved paragraphs so that both documents come back [cap:DO-61]', () => {
  const { xml, notes } = tracked(
    written(paragraphs(opening, costs, outlook, 'Appendix figures follow.')),
    written(paragraphs(outlook, 'A new paragraph about hiring.', opening, costs.replace('annual', 'quarterly'))),
  )
  expect(xml).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*<w:delText[^>]*>annual<\/w:delText>/s)
  expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*<w:t[^>]*>quarterly<\/w:t>/s)
  expect(xml).not.toMatch(/<w:delText[^>]*>Costs/)
  expect(notes).toEqual([])
})
it('W01 tracks rows, cells and whole tables [cap:DO-61]', () => {
  const head = ['Region', 'Sales']
  const { xml } = tracked(
    written(paragraphs(opening), table(head, ['North', '10'], ['South', '20'], ['Overseas trade', '40'])),
    written(paragraphs(opening), table(head, ['East', '30'], ['North', '10'], ['South', '25'])),
  )
  expect(xml).toMatch(/<w:trPr>(?:(?!<\/w:trPr>).)*<w:ins /s)
  expect(xml).toMatch(/<w:trPr>(?:(?!<\/w:trPr>).)*<w:del /s)
  tracked(
    written(paragraphs(opening), table(head, ['North', '10']), paragraphs(costs)),
    written(paragraphs(opening, costs), table(['Region', 'Sales', 'Costs'], ['North', '10', '7'])),
  )
})
it('W01 tracks notes, headers and formatted words, and says what a tracked change cannot show [cap:DO-61]', () => {
  const file = (word: string, bold: boolean): Uint8Array =>
      written(
        paragraphs(opening, costs),
        { edit: 'addFootnote', at: 'paragraph 1', text: `Audited in ${word}.` },
        {
          edit: 'setHeaderFooter',
          section: 'all',
          kind: 'header',
          pages: 'all',
          content: [{ paragraph: `Draft of ${word}` }],
        },
        { edit: 'setTextStyle', at: 'paragraph 2', part: { find: 'annual' }, style: { bold } },
      ),
    { notes } = tracked(file('March', false), file('April', true))
  expect(notes).toEqual([expect.stringContaining('formatting')])
})
it('W01 accepts what was still tracked and leaves both inputs as they were [cap:DO-61]', () => {
  const left = written(paragraphs(opening, costs)),
    file = api.documents.open(left, host)
  done(file.edit([{ edit: 'setText', at: 'paragraph 2', part: { find: 'annual' }, text: 'monthly', tracked: true }]))
  const right = done(file.save()),
    before = [Buffer.from(left), Buffer.from(right)]
  expect(Object.keys(api.documents)).toContain('trackComparison')
  const made = api.documents.trackComparison(left, right, host)
  expect(settled(made.snapshot, false)).toEqual([opening, costs])
  expect(settled(made.snapshot, true)).toEqual([opening, costs.replace('annual', 'monthly')])
  expect(made.notes).toEqual([expect.stringContaining('accepted')])
  expect([Buffer.from(left), Buffer.from(right)]).toEqual(before)
  expect(api.documents.trackComparison(left, left, host).notes).toEqual([])
})
