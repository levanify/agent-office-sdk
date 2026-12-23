import { isRefusal } from '@office/core'
import { documentPages, pages, readDocument } from '@office/doc'
import { picturePainter } from '@office/server'
import { beforeAll, describe, expect, it } from 'vitest'
import { structureOf } from '../engines/pdf-structure.ts'
import { documentWith } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const words = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const paragraph = (inside: string, look = ''): string => `<w:p><w:pPr>${look}</w:pPr>${inside}</w:p>`
const heading = (level: number, text: string, inside = words(text)): string =>
  paragraph(inside, `<w:pageBreakBefore/><w:outlineLvl w:val="${level - 1}"/>`)
const marked = (id: number, name: string, inside: string): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inside}<w:bookmarkEnd w:id="${id}"/>`
const field = (code: string, shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${words(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const body = [
  paragraph(`<w:hyperlink w:anchor="_Toc1">${words('Results entry')}</w:hyperlink>`),
  paragraph(field('HYPERLINK \\l "Costs"', 'Costs entry')),
  paragraph(`${words('See ')}${field('REF Costs \\h', 'Costs 2026')}`),
  paragraph(field('HYPERLINK "https://example.com/filing"', 'Filing')),
  paragraph(field('HYPERLINK "file:///etc/hosts"', 'Unsafe')),
  paragraph(`<w:hyperlink w:anchor="Nowhere">${words('Missing')}</w:hyperlink>`),
  heading(1, 'Results', marked(1, '_Toc1', words('Results'))),
  heading(2, 'Costs 2026', marked(2, 'Costs', words('Costs 2026'))),
  paragraph(marked(3, 'PrivateName', words('Body'))),
  heading(1, 'Outlook'),
].join('')

describe('the destinations in a document PDF', () => {
  let painter: Awaited<ReturnType<typeof picturePainter>>
  beforeAll(async () => {
    painter = await picturePainter(fontFolder)
  }, 60_000)
  const printed = async (place: string | undefined, content = body) => {
    const { doc } = readDocument(documentWith(content), 'Report'),
      chosen = pages(doc, place, documentPages(doc, painter.fonts))
    if (isRefusal(chosen)) throw Error(chosen.message)
    const made = await painter.pdf(chosen, 'Report')
    if (isRefusal(made)) throw Error(made.message)
    return structureOf(made.bytes)
  }
  it('T14 jumps from contents, bookmark links and references to their page and lists headings by level [cap:DO-73]', async () => {
    const made = await printed(undefined)
    expect(made.jumps).toEqual([
      { page: 1, words: 'Results entry', to: 'page 2' },
      { page: 1, words: 'Costs entry', to: 'page 3' },
      { page: 1, words: 'Costs 2026', to: 'page 3' },
      { page: 1, words: 'Filing', to: 'https://example.com/filing' },
    ])
    expect(made.entries).toEqual([
      { level: 1, title: 'Results', page: 2 },
      { level: 2, title: 'Costs 2026', page: 3 },
      { level: 1, title: 'Outlook', page: 4 },
    ])
    expect(made.names.toSorted()).toEqual(['Costs', '_Toc1'])
  }, 60_000)
  it('T14 leaves out targets that a selection of pages does not contain and keeps the page list without headings [cap:DO-73] [cap:DO-72]', async () => {
    const some = await printed('pages 1, 3')
    expect(some.jumps.map(({ words: said, to }) => [said, to])).toEqual([
      ['Costs entry', 'page 2'],
      ['Costs 2026', 'page 2'],
      ['Filing', 'https://example.com/filing'],
    ])
    expect(some.entries).toEqual([{ level: 1, title: 'Costs 2026', page: 2 }])
    expect(some.names).toEqual(['Costs'])
    const flat = await printed(undefined, paragraph(words('Only words')))
    expect(flat).toEqual({ jumps: [], entries: [{ level: 1, title: 'Page 1', page: 1 }], names: [] })
  }, 60_000)
  it('T14 keeps the hidden words of a heading out of the list of headings of a PDF [cap:DO-73]', async () => {
    const concealed = '<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve"> below our 41% margin</w:t></w:r>',
      made = await printed(undefined, heading(1, '', words('Price') + concealed) + heading(1, '', concealed))
    expect(made.entries.map(({ title }) => title)).toEqual(['Price'])
  }, 60_000)
})
