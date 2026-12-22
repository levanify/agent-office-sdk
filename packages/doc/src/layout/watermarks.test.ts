import { LocalSession, isRefusal } from '@office/core'
import { shelfContext, type Instruction } from '@office/draw'
import { child, everyElement, OfficePackage, unpackFiles, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, documentPages, openSnapshot } from '../public.ts'
import { done, fonts } from './section-widths.cases.ts'
const bytes = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
)
const host = { context: () => ({ ...shelfContext(), upload: (id: string) => (id === 'u_stamp' ? bytes : undefined) }) }
const mark = <T>(watermark: T, section = 'all') => ({
  edit: 'setHeaderFooter' as const,
  section,
  pages: 'all' as const,
  kind: 'header' as const,
  content: { watermark },
})
const text = { kind: 'text' as const, text: 'DRAFT <1>', opacity: 0.25 }
const picture = { kind: 'image' as const, description: 'Logo', upload: 'u_stamp', opacity: 0.3 }
function sample() {
  const file = documents.create('Draft', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'First' }, { paragraph: 'Second' }, { paragraph: 'Last' }],
      },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
      { edit: 'insertBreak', kind: 'page', where: { before: 'paragraph 3' } },
      { edit: 'setHeaderFooter', section: 'all', kind: 'header', pages: 'all', content: [{ paragraph: 'Kept' }] },
    ]),
  )
  return file
}
const items = (inside: readonly Instruction[]): Instruction[] =>
  inside.flatMap((i) => ('inside' in i ? items(i.inside) : [i]))
function preview(file: ReturnType<typeof sample>) {
  const pages = documentPages(openSnapshot(done(file.save())), fonts)
  return pages.seats.map((_, i) => items(pages.page(i)?.instructions ?? []))
}
function inspect(data: Uint8Array) {
  const pack = OfficePackage.open(data)
  return [...unpackFiles(data).keys()]
    .filter((s) => /^word\/header[^/]+\.xml$/.test(s))
    .flatMap((path) => {
      const e = pack.xml(path)
      return e
        ? [...everyElement(e)]
            .filter((node) => node.name === 'wp:anchor')
            .map((anchor) => ({ anchor, header: textOf(e) }))
        : []
    })
}
it('W05 repeats a centred text watermark behind the second section without replacing its header [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const file = sample()
  done(file.edit([mark(text, 'section 2')]))
  const data = done(file.exportOffice()).bytes
  const stamps = inspect(data)
  expect(stamps).toHaveLength(1)
  const stamp = stamps[0]
  expect(stamp?.header).toContain('Kept')
  expect(stamp?.header).toContain(text.text)
  expect(stamp?.anchor.attributes['behindDoc']).toBe('1')
  for (const axis of ['wp:positionH', 'wp:positionV']) {
    const at = child(stamp?.anchor, axis)
    expect(at?.attributes['relativeFrom']).toBe('page')
    expect(child(at, 'wp:align')?.children).toEqual(['center'])
  }
  const again = done(documents.importOffice(data, 'Watermarked.docx', host))
  for (const each of [file, again]) {
    const pages = preview(each)
    expect(
      pages.map((row) =>
        row
          .filter((item) => item.kind === 'glyphs' && item.opacity === 0.25)
          .map((item) => (item.kind === 'glyphs' ? item.text : ''))
          .join(''),
      ),
    ).toEqual(['', text.text, text.text])
    for (const row of pages.slice(1))
      expect(row.findIndex((i) => i.kind === 'glyphs' && i.opacity === 0.25)).toBeLessThan(
        row.findIndex((i) => i.kind === 'glyphs' && i.opacity !== 0.25),
      )
    expect(done(each.read({ what: 'outline' })).outline?.find((i) => i.place === 'section 2')?.title).toContain(
      'Watermark: DRAFT <1> (25%)',
    )
  }
})
it('W05 embeds one header image per story and can remove, undo and restore it without losing words [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const file = sample()
  done(file.edit([mark(text), mark(picture)]))
  const data = done(file.exportOffice()).bytes
  expect(
    [...unpackFiles(data)].filter(([key]) => key.startsWith('word/media/')).map(([, value]) => [...value]),
  ).toEqual([[...bytes]])
  const again = done(documents.importOffice(data, 'Photo.docx', host))
  for (const each of [file, again]) {
    const pages = preview(each)
    expect(pages).toHaveLength(3)
    for (const row of pages) {
      const images = row.filter((i) => i.kind === 'picture')
      expect(images).toHaveLength(1)
      expect(images[0]?.opacity).toBe(0.3)
      expect(images[0]?.frame.width).toBeCloseTo(2 * (images[0]?.frame.height ?? 0))
      expect(
        row
          .filter((i) => i.kind === 'glyphs')
          .map((i) => i.text)
          .join(''),
      ).toContain('Kept')
      expect(row.some((i) => i.kind === 'glyphs' && i.opacity === 0.25)).toBe(false)
    }
  }
  const session = new LocalSession(doc, done(again.save()), host)
  function count() {
    const reader = session.reader
    if (reader === undefined) throw Error('No active document')
    return items(documentPages(reader, fonts).page(0)?.instructions ?? []).filter((i) => i.kind === 'picture').length
  }
  done(session.applyBatch([mark(null)]))
  expect(count()).toBe(0)
  done(session.undo())
  expect(count()).toBe(1)
  done(session.redo())
  expect(count()).toBe(0)
})
it('W05 refuses missing or malformed watermarks atomically [cap:DO-27] [cap:CMD-DOCUMENT-SET-HEADER-FOOTER]', () => {
  const session = new LocalSession(doc, done(sample().save()), host)
  for (const bad of [
    mark({ ...picture, upload: 'foreign' }),
    mark({ ...text, opacity: 0 }),
    mark({ ...text, opacity: 1.01 }),
    mark({ ...text, text: ' ' }),
    mark({ ...text, text: 'x'.repeat(49) }),
    mark({ ...text, text: 'a\nb' }),
    { ...mark(text), kind: 'footer' },
    { ...mark(text), pages: 'even' },
  ]) {
    const prior = session.revision
    expect(isRefusal(session.applyBatch([mark(text), bad]))).toBe(true)
    expect(session.revision).toBe(prior)
  }
})
