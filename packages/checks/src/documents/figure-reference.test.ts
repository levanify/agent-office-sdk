import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { documents, documentPages, openSnapshot, read, writeDocument } from '@office/doc'
import { loadFonts } from '@office/draw'
import { checkPackage, everyElement, OfficePackage, textOf, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom } from './sample-document.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
const text = (p: Element, kind: string) =>
  [...everyElement(p)]
    .filter((e) => e.name === kind)
    .map((e) => textOf(e))
    .join('')
function saved(bytes: Uint8Array) {
  const pack = OfficePackage.open(bytes)
  expect(checkPackage(pack)).toEqual([])
  const root = pack.xml('word/document.xml')
  if (!root) throw Error('No document')
  const paragraphs = [...everyElement(root)].filter((e) => e.name === 'w:p')
  const destinations = new Map<string, string>()
  for (const p of paragraphs)
    for (const mark of everyElement(p)) {
      if (mark.name === 'w:bookmarkStart') destinations.set(mark.attributes['w:name'] ?? '', text(p, 'w:t'))
    }
  return paragraphs.slice(0, 2).map((p) => {
    const [field, key] = text(p, 'w:instrText').trim().split(/\s+/)
    return [field, text(p, 'w:t'), destinations.get(key ?? '')]
  })
}
it('W09 updates the number and page together when a captioned Word picture moves ahead of another [cap:DO-48]', async () => {
  const context = contextFrom('j'),
    host = { context: () => context }
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const picture = (description: string) => ({ picture: { upload: 'u_logo', description } })
  const file = documents.create('Figure references', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'See ' },
          { paragraph: 'Page ' },
          picture('North'),
          { paragraph: '' },
          picture('South'),
          { paragraph: 'More' },
        ],
      },
      { edit: 'insertBreak', where: { after: 'paragraph 4' }, kind: 'section' },
      { edit: 'addCaption', at: 'picture 1', text: 'North' },
      { edit: 'addCaption', at: 'picture 2', text: 'South' },
      { edit: 'addReference', at: 'paragraph 1', to: 'picture 2', show: 'number' },
      { edit: 'addReference', at: 'paragraph 2', to: 'picture 2', show: 'page' },
    ]),
  )
  const inspect = (report: typeof file, n: number) => {
    const doc = openSnapshot(done(report.save())),
      pages = documentPages(doc, fonts)
    const content = done(
      read(doc, { what: 'content', place: undefined, limit: 2, after: undefined, role: 'editor' }, pages),
    )
    const figure = 'Figure ' + n
    expect(content.text?.map((x) => x.text)).toEqual(['See ' + figure, 'Page ' + n])
    const bytes = writeDocument(doc, { copy: 'full', pageOf: pages.numberOf }).bytes
    expect(saved(bytes)).toEqual([
      ['REF', 'See ' + figure, figure + ': South'],
      ['PAGEREF', 'Page ' + n, figure + ': South'],
    ])
    return bytes
  }
  inspect(file, 2)
  done(file.edit([{ edit: 'moveBlocks', blocks: ['paragraph 6', 'paragraph 7'], where: { before: 'paragraph 3' } }]))
  inspect(file, 1)
  done(file.undo())
  inspect(file, 2)
  done(file.redo())
  const copy = done(documents.importOffice(inspect(file, 1), 'Moved.docx', host))
  inspect(copy, 1)
})
