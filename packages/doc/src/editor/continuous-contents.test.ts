import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot, writeDocument, type DocReader } from '../public.ts'
import { PageSource } from './page-source.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
const host = { context: shelfContext }
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const wordsIn = (items: readonly Instruction[]): readonly string[] =>
  items.flatMap((i) => ('inside' in i ? wordsIn(i.inside) : i.kind === 'glyphs' ? [i.text] : []))
function drawn(doc: DocReader, width?: number) {
  const source = new PageSource(fonts),
    pages = source.pages(doc, undefined, 0, undefined, width)
  source.whole()
  const words = Array.from({ length: pages.count }, (_, i) => wordsIn(pages.page(i)?.instructions ?? [])).flat()
  return {
    pages,
    text: words.join('|'),
    dots: words.filter((word) => /^\.{5,}$/.test(word)).length,
    unknown: words.filter((word) => word.includes('?')).length,
  }
}
function report() {
  const file = documents.create('Report', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Results', named: 'Heading 1' },
          { paragraph: 'Why did it rise?' },
          { paragraph: 'Outlook', named: 'Heading 1', style: { startOnNewPage: true } },
        ],
      },
      { edit: 'insertContents', where: 'start', from: 1, to: 1, title: 'Contents' },
    ]),
  )
  return file
}

it('W06 W08 draws contents without page numbers and dots in the continuous layout, where there are no pages [cap:DO-23]', () => {
  const file = report(),
    saved = done(file.save()),
    bytes = done(file.exportOffice()).bytes,
    doc = openSnapshot(saved),
    print = drawn(doc),
    flow = drawn(doc, 700)
  expect(print).toMatchObject({ dots: 2, unknown: 1 })
  expect(flow.text).toContain('Why did it rise?')
  expect(flow).toMatchObject({ dots: 0, unknown: 1 })
  expect(drawn(doc).text).toBe(print.text)
  expect(done(file.save())).toEqual(saved)
  expect(done(file.exportOffice()).bytes).toEqual(bytes)

  const entry = doc.paragraphs.find((p) => doc.inline(p).text.startsWith('Outlook\t'))?.attributes['k']
  if (entry === undefined) throw new Error('Missing entry')
  const block = doc.blocks.find(({ id }) => id === entry)?.id
  if (block === undefined) throw new Error('Missing entry')
  for (const offset of [0, 4, 7]) {
    const caret = flow.pages.caretAt({ block, offset })
    if (caret === undefined) throw new Error('Missing caret')
    expect(flow.pages.placeAt(caret.page, caret.x, caret.top + caret.height / 2)).toMatchObject({ block, offset })
  }
})

it('W06 W08 still draws the page numbers that a Word file brought along in the continuous layout [cap:DO-23]', () => {
  const made = openSnapshot(done(report().save())),
    numbered = writeDocument(made, { copy: 'full', pageOf: drawn(made).pages.numberOf }).bytes,
    doc = openSnapshot(done(done(documents.importOffice(numbered, 'Report.docx', host)).save())),
    flow = drawn(doc, 700)
  expect(flow).toMatchObject({ dots: 2, unknown: 1 })
  expect(flow.text).toMatch(/Outlook.*\|2\b/)
})

it('W06 W08 draws a subject index without page numbers in the continuous layout [cap:DO-23] [cap:DO-50]', () => {
  const file = report(),
    at = openSnapshot(done(file.save())).blocks.at(-1)?.id
  done(file.edit([{ edit: 'setSubjectIndex', at, levels: ['Income'] }]))
  const doc = openSnapshot(done(file.save()))
  expect(drawn(doc).text).toMatch(/Income\s+(\|)?2/)
  const flow = drawn(doc, 700)
  expect(flow.text).toContain('Income')
  expect(flow).toMatchObject({ dots: 0, unknown: 1 })
})
