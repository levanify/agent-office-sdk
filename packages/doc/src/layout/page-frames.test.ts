import { readFile } from 'node:fs/promises'
import { LocalSession, isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook } from '@office/draw'
import { child, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { doc, documentPages, documents, openSnapshot } from '../public.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
})
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
const section = (file: ReturnType<typeof documents.create>) =>
  child(child(OfficePackage.open(done(file.exportOffice()).bytes).xml('word/document.xml'), 'w:body'), 'w:sectPr')
it('W05 binds facing sheets independently of numbered pages and retains distinct frame edges in Word [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', () => {
  const file = documents.create('Inside edge', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Cover' }, { paragraph: 'Body' }, { paragraph: 'End' }],
      },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } },
      { edit: 'setPageNumbers', section: 'section 2', start: 1 },
      { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all', content: [{ paragraph: 'Bound' }] },
      { edit: 'setSection', section: 'all', paper: 'Letter', margins: { left: 60, right: 40, top: 72, bottom: 72 } },
    ]),
  )
  const target = { edit: 'setSection', section: 'section 2' } as const
  const top = { edge: 'top', line: { dash: 'dashed', colour: '#123456', width: 1.25 }, space: 8 } as const
  const left = { edge: 'left', line: { dash: 'dotted', width: 1 }, space: 4 } as const
  const edited = file.edit([
    { edit: 'setSection', section: 'all', mirror: true },
    { ...target, gutter: 12, gutterSide: 'left', border: left },
    { ...target, border: top },
  ])
  expect(edited).not.toHaveProperty('refused')
  const check = (book: typeof file) => {
    const pages = documentPages(openSnapshot(done(book.save())), fonts)
    expect(
      pages.seats.map(({ page }, i) => [page.label, page.regions[0]?.columns[0]?.x, pages.parts(i)?.header[0]?.x]),
    ).toEqual([
      ['1', 60, 60],
      ['2', undefined, undefined],
      ['1', 72, 72],
      ['2', 40, 40],
    ])
    expect(pages.page(1)?.instructions).toEqual([])
    expect(
      pages.page(3)?.instructions.find((item) => item.kind === 'path' && item.path === 'M36 64H540'),
    ).toMatchObject({ stroke: { colour: '#123456', width: 1.25 } })
    expect(pages.page(2)?.instructions).toContainEqual(expect.objectContaining({ kind: 'path', path: 'M68 64H572' }))
    const last = section(book),
      border = child(last, 'w:pgBorders')
    expect(child(last, 'w:pgMar')?.attributes).toMatchObject({ 'w:gutter': '240', 'w:left': '1200', 'w:right': '800' })
    expect(border?.children.map((c) => (typeof c === 'string' ? c : c.name))).toEqual(['w:top', 'w:left'])
    expect(child(border, 'w:top')?.attributes).toMatchObject({
      'w:val': 'dashed',
      'w:sz': '10',
      'w:space': '8',
      'w:color': '123456',
    })
    const title = done(book.read({ what: 'outline' })).outline?.find((item) => item.place === 'section 2')?.title
    expect(title).toContain('12 pt left gutter')
    expect(title).toContain('top dashed')
  }
  check(file)
  done(file.undo())
  expect(child(section(file), 'w:pgBorders')).toBeUndefined()
  expect(child(section(file), 'w:pgMar')?.attributes['w:gutter']).toBe('0')
  done(file.redo())
  check(documents.open(done(file.save()), host))
  const copy = done(documents.importOffice(done(file.exportOffice()).bytes, 'Binding.docx', host))
  check(copy)
  done(copy.edit([{ ...target, gutterSide: 'right', border: { edge: 'top', line: 'none' } }]))
  expect(documentPages(openSnapshot(done(copy.save())), fonts).seats.map(({ page }) => page.shape.left)).toEqual([
    60, 52, 60, 52,
  ])
  expect(child(section(copy), 'w:rtlGutter')).toBeDefined()
  expect(child(child(section(copy), 'w:pgBorders'), 'w:left')?.attributes['w:val']).toBe('dotted')
  expect(child(child(section(copy), 'w:pgBorders'), 'w:top')).toBeUndefined()
  done(copy.edit([{ ...target, gutter: 0, border: { edge: 'all', line: 'none' } }]))
  expect(child(section(copy), 'w:pgBorders')).toBeUndefined()
})
it('W05 rejects invalid frame edits and impossible binding without changing the section [cap:DO-28] [cap:CMD-DOCUMENT-SET-SECTION]', () => {
  const file = new LocalSession(doc, done(documents.create('Original', host).save()), host),
    current = () => done(documents.open(done(file.save()), host)),
    original = section(current())
  for (const invalid of [
    { gutter: -1 },
    { gutter: 600 },
    { gutterSide: 'wrong' },
    { border: { edge: 'all', line: { width: 13 } } },
    { border: { edge: 'top', line: {}, space: 32 } },
    { border: { edge: 'wrong', line: 'none' } },
  ]) {
    expect(file.applyBatch([{ edit: 'setSection', section: 'all', margins: { left: 60 }, ...invalid }])).toHaveProperty(
      'refused',
    )
    expect(section(current())).toEqual(original)
  }
})
