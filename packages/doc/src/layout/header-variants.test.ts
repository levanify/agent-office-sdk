import { expect, it } from 'vitest'
import { documents, documentPages, openSnapshot } from '../public.ts'
import { host, fonts, done } from './section-widths.cases.ts'
const stamp = {
  section: 'all',
  pages: 'all',
  edit: 'setHeaderFooter',
  kind: 'header',
  content: { watermark: { kind: 'text', text: 'SAMPLE', opacity: 0.5 } },
} as const
it('W05 starts a watermark without a prior header and protects the section after it [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const file = documents.create('Section', host)
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'One' }, { paragraph: 'Two' }] },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
      { ...stamp, section: 'section 1' },
    ]),
  )
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Draft.docx', host))
  for (const book of [file, copy]) {
    const sections = done(book.read({ what: 'outline' })).outline?.filter((x) => x.place.startsWith('section '))
    expect(sections?.map((x) => x.title.includes('Watermark: SAMPLE (50%)'))).toEqual([true, false])
  }
})
it('W05 keeps title, even, usual and footer text separate when the mark changes [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const file = documents.create('Three headers', host)
  const edge = (pages: 'all' | 'first' | 'even', paragraph: string, kind: 'header' | 'footer' = 'header') => ({
    edit: 'setHeaderFooter' as const,
    section: 'all',
    kind,
    pages,
    content: [{ paragraph }],
  })
  done(
    file.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'A' }, { paragraph: 'B' }, { paragraph: 'C' }] },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 2' } },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } },
      edge('all', 'Regular'),
      edge('first', 'Opening'),
      edge('even', 'Facing'),
      edge('all', 'Signed', 'footer'),
      stamp,
    ]),
  )
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Headers.docx', host))
  for (const book of [file, copy]) {
    const pages = documentPages(openSnapshot(done(book.save())), fonts)
    expect(pages.seats).toHaveLength(3)
    for (const [i, heading] of ['Opening', 'Facing', 'Regular'].entries()) {
      const page = JSON.stringify(pages.page(i)?.instructions)
      expect(page).toContain('SAMPLE')
      expect(page).toContain(heading)
      expect(page).toContain('Signed')
    }
  }
})
