import { readFile } from 'node:fs/promises'
import { loadFonts, pageAsSvg, shelfContext, type Matrix } from '@office/draw'
import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const stream = (body: string, attrs = ''): string => `<< /Length ${body.length} ${attrs} >>\nstream\n${body}\nendstream`
function fixture(second = 'BT ET', kids = '4 0 R 3 0 R', trailer = '', image = 'invalid', rotation = 90, first = '0 0 1 rg 10 20 30 40 re f', resources = '<< >>', link?: string): Uint8Array {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Count 2 /Kids [${kids}] /MediaBox [0 0 200 100] >>`,
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Resources << /XObject << /Scan 7 0 R >> >> >>',
    `<< /Type /Page /Parent 2 0 R /CropBox [10 20 190 90] /Rotate ${rotation} /Resources ${resources} /Contents 5 0 R${link === undefined ? '' : ' /Annots [8 0 R]'} >>`,
    stream(first),
    stream(second),
    stream(image, '/Type /XObject /Subtype /Image /Filter /DCTDecode /Width 12 /Height 16 /ColorSpace /DeviceRGB /BitsPerComponent 8'),
  ]
  if (link !== undefined) objects.push(link)
  let pdf = '%PDF-1.4\n', rows = '0000000000 65535 f \n'
  for (const [i, body] of objects.entries()) {
    rows += `${String(pdf.length).padStart(10, '0')} 00000 n \n`
    pdf += `${i + 1} 0 obj\n${body}\nendobj\n`
  }
  const xref = pdf.length
  pdf += `xref\n0 ${objects.length + 1}\n${rows}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R ${trailer} >>\nstartxref\n${xref}\n%%EOF\n`
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
it('L09 renders the cited rotated crop in page tree order without decoding the next page [cap:PD-01]', () => {
  const bytes = fixture(), pdf = done(openPdf(bytes))
  bytes.fill(0)
  expect(pdf.count).toBe(2)
  const request = { page: 1, scale: 2, region: { x: 5, y: 3, width: 50, height: 100 } }
  const page = done(pdf.render(request))
  expect(page).toMatchObject({ id: '4 0 R', matrix: [0, 2, 2, 0, -50, -26], drawing: { width: 100, height: 200, sourceNumber: 1, notExact: [] } })
  expect(JSON.stringify(page.drawing.instructions)).toContain('#0000FF')
  expect(JSON.stringify(page.drawing.instructions)).toContain('M10 20')
  expect(done(pdf.render(request))).toEqual(page)
  expect(pdf.render({ page: 2 })).toHaveProperty('refused', 'unsupported')
})
it('L09 refuses a missing or excessive region, cyclic page tree and encrypted input [cap:PD-01]', () => {
  const pdf = done(openPdf(fixture()))
  for (const page of [0, 3, 1.2]) expect(pdf.render({ page })).toHaveProperty('refused', 'invalid')
  for (const scale of [0, Number.NaN, Infinity, 1000]) expect(pdf.render({ page: 1, scale })).toHaveProperty('refused', 'invalid')
  expect(pdf.render({ page: 1, region: { x: 65, y: 0, width: 6, height: 1 } })).toHaveProperty('refused', 'invalid')
  expect(openPdf(fixture('', '2 0 R 3 0 R'))).toHaveProperty('refused', 'invalid')
  expect(openPdf(fixture('', undefined, '/Encrypt 7 0 R'))).toHaveProperty('refused', 'unsupported')
  expect(openPdf(fixture().slice(0, -20))).toHaveProperty('refused', 'invalid')
})
const scanBytes = () => Buffer.from('/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAIBAQEBAQIBAQECAgICAgQDAgICAgUEBAMEBgUGBgYFBgYGBwkIBgcJBwYGCAsICQoKCgoKBggLDAsKDAkKCgr/2wBDAQICAgICAgUDAwUKBwYHCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgr/wAARCAAQAAwDASIAAhEBAxEB/8QAFgABAQEAAAAAAAAAAAAAAAAACAcJ/8QAKhAAAAUDAwMCBwAAAAAAAAAAAQIDBAUGBxMIERIUFRcAGAkjJCUyNEP/xAAUAQEAAAAAAAAAAAAAAAAAAAAA/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAwDAQACEQMRAD8A1W1He7PzNM+MvdN2P6fovHHijsv66XPp+/8A3H8+fPP/AEyY/lY/V9slE1bC2ogmdd1NVMvMHYgvIOq3TiSyyaioir07oIdJNjkR5gju3KKYgkAgdURFQ4v1q2utLUepmpZmprI2smHy3R55Go/h01XXb1bZkgUuScYOCN32xQApcZQwlKVE25kjD6WmlyqrnV1ahGsrp1kxm3Ui+WPHrtLUS9FqItiCCWNaMmHTh2RTImqYFDimU6Z0xKTjsooH/9k=', 'base64')
it('L09 paints only the cited embedded scan and keeps JPEG bytes isolated across reads [cap:PD-01]', async () => {
  const jpeg = scanBytes()
  const source = fixture('q 200 0 0 100 0 0 cm /Scan Do Q', undefined, undefined, jpeg.toString('latin1'))
  const reader = done(openPdf(source))
  const vector = done(reader.render({ page: 1 }))
  const scan = done(reader.render({ page: 2 }))
  expect(vector.media.size).toBe(0)
  expect(scan.drawing).toMatchObject({ width: 200, height: 100, notExact: [] })
  const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
  const svg = pageAsSvg(scan.drawing, fonts, ({ media }) => {
    const image = scan.media.get(media)
    return image === undefined ? undefined : `data:${image.type};base64,${Buffer.from(image.bytes).toString('base64')}`
  })
  expect(svg).toContain(jpeg.toString('base64'))
  expect(scan.media.size).toBe(1)
  const [image] = scan.media.values()
  expect(image?.type).toBe('image/jpeg')
  image?.bytes.fill(0)
  const [again] = done(reader.render({ page: 2 })).media.values()
  expect(Buffer.from(again?.bytes ?? []).equals(jpeg)).toBe(true)
  const damaged = done(openPdf(fixture('q 200 0 0 100 0 0 cm /Scan Do Q')))
  expect(damaged.render({ page: 2 })).toHaveProperty('refused', 'invalid')
})
it('L09 reuses sized previews by revision and never requests the adjacent full page [cap:PD-02]', () => {
  const first = done(openPdf(fixture('0 0 1 rg 1 2 3 4 re f')))
  const small = done(first.thumbnail({ page: 1, size: 90 }))
  expect(small.drawing).toMatchObject({ width: 35, height: 90, sourceNumber: 1 })
  expect(done(first.thumbnail({ page: 1, size: 90 })).drawing).toBe(small.drawing)
  expect(done(first.thumbnail({ page: 1, size: 36 })).drawing).toMatchObject({ width: 14, height: 36 })
  expect(done(first.render({ page: 1 })).drawing).toMatchObject({ width: 70, height: 180 })
  const next = done(openPdf(fixture('1 0 0 rg 1 2 3 4 re f')))
  expect(JSON.stringify(done(first.thumbnail({ page: 2, size: 100 })).drawing)).toContain('#0000FF')
  expect(JSON.stringify(done(next.thumbnail({ page: 2, size: 100 })).drawing)).toContain('#FF0000')
  expect(Object.isFrozen(small.drawing.instructions)).toBe(true)
})
it('L09 refuses invalid thumbnail dimensions and keeps an unsupported page independent [cap:PD-02]', () => {
  const pdf = done(openPdf(fixture()))
  for (const size of [0, 2.5, 513, Number.NaN]) expect(pdf.thumbnail({ page: 1, size })).toHaveProperty('refused', 'invalid')
  expect(pdf.thumbnail({ page: 3, size: 100 })).toHaveProperty('refused', 'invalid')
  expect(pdf.thumbnail({ page: 2, size: 100 })).toHaveProperty('refused', 'unsupported')
  expect(done(pdf.thumbnail({ page: 1, size: 90 })).drawing.width).toBe(35)
})
it('L09 evicts old previews and keeps caller edits out of cached scan bytes [cap:PD-02]', () => {
  const jpeg = scanBytes(), pdf = done(openPdf(fixture('q 200 0 0 100 0 0 cm /Scan Do Q', undefined, undefined, jpeg.toString('latin1'))))
  const request = { page: 2, size: 64 }, first = done(pdf.thumbnail(request))
  for (const image of first.media.values()) image.bytes.fill(0)
  const [again] = done(pdf.thumbnail(request)).media.values()
  expect(Buffer.from(again?.bytes ?? []).equals(jpeg)).toBe(true)
  for (let size = 100; size < 132; size++) done(pdf.thumbnail({ page: 1, size }))
  const rebuilt = done(pdf.thumbnail(request))
  expect(rebuilt.drawing).not.toBe(first.drawing)
  expect(rebuilt.drawing).toEqual(first.drawing)
})
it('L09 holds a chosen PDF point under the pointer across zoom, rotation and navigation [cap:PD-03]', () => {
  const position = { x: 40, y: 30 }, anchor = { x: 110, y: 80 }
  const project = ([a, b, c, d, e, f]: Matrix, { x, y }: { readonly x: number; readonly y: number }) => ({ x: a * x + c * y + e, y: b * x + d * y + f })
  for (const [rotation, x, y, width, height] of [[0, 30, 60, 180, 70], [90, 10, 30, 70, 180], [180, 150, 10, 180, 70], [270, 60, 150, 70, 180]] as const) {
    const pdf = done(openPdf(fixture(undefined, undefined, undefined, undefined, rotation)))
    const home = done(pdf.navigate({ page: 1, zoom: 1 }))
    expect(home.frame).toEqual({ x: 0, y: 0, width, height })
    expect(project(home.matrix, position)).toEqual({ x, y })
    expect(home.matrix).toEqual(done(pdf.render({ page: 1 })).matrix)
    for (const zoom of [0.5, 2, 4]) {
      const view = done(pdf.navigate({ page: 1, zoom, position, anchor }))
      expect(view.frame).toEqual({ x: anchor.x - zoom * x, y: anchor.y - zoom * y, width: width * zoom, height: height * zoom })
      expect(project(view.matrix, position)).toEqual(anchor)
      expect(project(view.inverse, anchor)).toEqual(position)
    }
    expect(done(pdf.navigate({ page: 2, zoom: 2 }))).toMatchObject({ id: '3 0 R', frame: { x: 0, y: 0, width: 400, height: 200 } })
  }
})
it('L09 refuses invalid navigation before changing the current view [cap:PD-03]', () => {
  const pdf = done(openPdf(fixture())), first = done(pdf.navigate({ page: 1, zoom: 1 }))
  for (const zoom of [0, 17, Infinity, Number.NaN]) expect(pdf.navigate({ page: 1, zoom })).toHaveProperty('refused', 'invalid')
  expect(pdf.navigate({ page: 0, zoom: 1 })).toHaveProperty('refused', 'invalid')
  expect(pdf.navigate({ page: 1, zoom: 1, position: { x: 1, y: 50 }, anchor: { x: 5, y: 5 } })).toHaveProperty('refused', 'invalid')
  expect(done(pdf.navigate({ page: 1, zoom: 1 }))).toEqual(first)
})
const face = '<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 68 /Widths [600 500 400 700] /FontDescriptor << /Type /FontDescriptor /FontName /Helvetica /Ascent 800 /Descent -200 >> >> >> >>'
const lettering = 'BT /F1 10 Tf 40 40 Td (AB) Tj (CD) Tj 0 20 Td (ABCD) Tj ET'
const searchable = (first = lettering, fonts = face) => done(openPdf(fixture('', undefined, undefined, undefined, 90, first, fonts)))
it('L09 finds a word across PDF runs with rotated per-glyph bounds in stable order [cap:PD-04]', () => {
  const pdf = searchable(), matches = done(pdf.search({ query: 'bc' }))
  expect(matches).toHaveLength(2)
  expect(matches[0]).toEqual({ page: 1, id: '4 0 R', text: 'BC', quads: [[28, 36, 28, 41, 18, 41, 18, 36], [28, 41, 28, 45, 18, 45, 18, 41]] })
  expect(matches[1]?.quads[0]).toEqual([48, 36, 48, 41, 38, 41, 38, 36])
  expect(done(pdf.search({ query: 'BC', first: 1, last: 1, caseSensitive: true }))).toEqual(matches)
  expect(done(pdf.search({ query: 'bc', caseSensitive: true }))).toEqual([])
  expect(done(pdf.search({ query: 'DA' }))).toEqual([])
  expect(done(pdf.search({ query: 'BC', first: 2 }))).toEqual([])
  expect(done(searchable('BT /F1 10 Tf 40 40 Td (AA) Tj ET').search({ query: 'BC' }))).toEqual([])
})
it('L09 refuses malformed search ranges and unsupported font mapping without guessing positions [cap:PD-04]', () => {
  const pdf = searchable()
  for (const request of [{ query: '' }, { query: 'A', first: 2, last: 1 }, { query: 'A', last: 3 }, { query: 'A', first: 0 }]) expect(pdf.search(request)).toHaveProperty('refused', 'invalid')
  expect(searchable(lettering, face.replace('/WinAnsiEncoding', '/Custom')).search({ query: 'AB' })).toHaveProperty('refused', 'unsupported')
  expect(searchable('BT /F1 10 Tf 40 40 Td (AZ) Tj ET').search({ query: 'A' })).toHaveProperty('refused', 'unsupported')
})

const hierarchy = [
  { title: 'Part (I)', page: 1, depth: 0 },
  { title: 'Résumé 👋', page: 2, depth: 1 },
  { title: 'Notes', page: 1, depth: 1 },
  { title: 'End', page: 2, depth: 0 },
]
it('L09 saves linked PDF outlines with stable Fit destinations and edits them after reopening [cap:PD-05]', () => {
  const bytes = fixture(), pdf = done(openPdf(bytes)), draft = done(pdf.edit('editor', shelfContext()))
  expect(done(draft.save())).toEqual(bytes)
  expect(done(draft.setBookmarks({ revision: 0, entries: hierarchy }))).toBe(1)
  const saved = done(draft.save()), content = new TextDecoder().decode(saved)
  expect(content).toContain('/Outlines 8 0 R')
  expect(content).toContain('/First 9 0 R /Last 12 0 R /Count 4')
  expect(content).toContain('/First 10 0 R /Last 11 0 R /Count 2')
  expect(content).toContain('/Dest [3 0 R /Fit]')
  expect(content).toContain('/Dest [4 0 R /Fit]')
  expect(content).toContain('/Title <FEFF005200E900730075006D00E90020D83DDC4B>')
  const reopened = done(openPdf(saved)), next = done(reopened.edit('owner', shelfContext()))
  expect(done(reopened.bookmarks())).toEqual(hierarchy)
  expect(done(reopened.render({ page: 1 }))).toEqual(done(pdf.render({ page: 1 })))
  expect(done(reopened.navigate({ page: done(reopened.bookmarks())[1]?.page ?? 0, zoom: 1 })).id).toBe('3 0 R')
  const retargeted = hierarchy.map((item, index) => index === 1 ? { ...item, page: 1, title: 'New' } : item)
  done(next.setBookmarks({ revision: 0, entries: retargeted }))
  const updated = done(next.save())
  expect(done(done(openPdf(updated)).bookmarks())).toEqual(retargeted)
  expect(new TextDecoder().decode(updated)).not.toContain('D83DDC4B')
  done(next.setBookmarks({ revision: 1, entries: [] }))
  const cleared = done(next.save())
  expect(done(done(openPdf(cleared)).bookmarks())).toEqual([])
  expect(new TextDecoder().decode(cleared)).not.toContain('/Outlines')
  expect(done(pdf.bookmarks())).toEqual([])
  expect(done(reopened.bookmarks())).toEqual(hierarchy)
})
it('L09 isolates PDF outline edits, rejects stale changes and preserves undo on retry [cap:PD-05]', () => {
  const bytes = fixture(), pdf = done(openPdf(bytes)), draft = done(pdf.edit('editor', shelfContext())), other = done(pdf.edit('editor', shelfContext()))
  const change = { revision: 0, entries: hierarchy }
  expect(done(draft.setBookmarks(change))).toBe(1)
  const saved = done(draft.save())
  expect(done(draft.setBookmarks(change))).toBe(1)
  expect(draft.setBookmarks({ revision: 0, entries: [] })).toHaveProperty('refused', 'changed_since')
  expect(done(draft.undo())).toBe(2)
  expect(done(draft.save())).toEqual(bytes)
  expect(done(draft.redo())).toBe(3)
  expect(done(draft.save())).toEqual(saved)
  expect(done(other.save())).toEqual(bytes)
  const damaged = Uint8Array.from(new TextEncoder().encode(new TextDecoder().decode(saved).replace('/Next 11 0 R', '/Next 10 0 R')))
  expect(done(openPdf(damaged)).bookmarks()).toHaveProperty('refused', 'invalid')
})
it('L09 refuses unauthorized PDF writes and invalid bookmark trees without changing bytes [cap:PD-05]', () => {
  const bytes = fixture(), pdf = done(openPdf(bytes))
  expect(pdf.edit('viewer', shelfContext())).toHaveProperty('refused', 'not_allowed')
  expect(pdf.edit('commenter', shelfContext())).toHaveProperty('refused', 'not_allowed')
  const draft = done(pdf.edit('editor', shelfContext()))
  for (const change of [{ page: 0 }, { page: 3 }, { title: ' ' }, { title: '\u0000' }, { title: '\ud800' }, { depth: 1 }, { depth: -1 }]) {
    expect(draft.setBookmarks({ revision: 0, entries: [{ page: 1, title: 'Page', depth: 0, ...change }] })).toHaveProperty('refused', 'invalid')
  }
  expect(done(draft.save())).toEqual(bytes)
  expect(draft.undo()).toHaveProperty('refused', 'invalid')
})

const annotation = '<< /Type /Annot /Subtype /Link /Rect [10 30 50 60] /Border [0 0 0] /Dest [3 0 R /Fit] >>'
const linkedPdf = (link = annotation) => fixture('', undefined, undefined, undefined, 90, undefined, undefined, link)
const destination = { revision: 0, id: 'l_8g0R', target: 1 }
it('L09 retargets a PDF page link and navigates to the saved page without moving the rectangle [cap:PD-06]', () => {
  const original = done(openPdf(linkedPdf())), draft = done(original.edit('editor', shelfContext()))
  const link = { id: 'l_8g0R', page: 1, target: 2, rect: [10, 30, 50, 60] }
  expect(original.links()).toEqual([link])
  expect(done(draft.setLinkTarget(destination))).toBe(1)
  expect(done(draft.setLinkTarget(destination))).toBe(1)
  expect(draft.links()).toEqual([{ ...link, target: 1 }])
  const saved = done(draft.save()), reopened = done(openPdf(saved))
  expect(new TextDecoder().decode(saved)).toContain('/Dest [4 0 R /Fit]')
  expect(reopened.links()).toEqual([{ ...link, target: 1 }])
  expect(done(reopened.navigate({ page: reopened.links()[0]?.target ?? 0, zoom: 1 })).id).toBe('4 0 R')
  expect(done(reopened.render({ page: 1 }))).toEqual(done(original.render({ page: 1 })))
  expect(original.links()).toEqual([link])
})
it('L09 replays mixed PDF link and bookmark history and refuses stale or missing targets [cap:PD-06]', () => {
  const bytes = linkedPdf(), pdf = done(openPdf(bytes)), draft = done(pdf.edit('owner', shelfContext()))
  expect(draft.setLinkTarget({ ...destination, target: 3 })).toHaveProperty('refused', 'invalid')
  expect(draft.setLinkTarget({ ...destination, id: 'l_9g0R' })).toHaveProperty('refused', 'deleted')
  done(draft.setLinkTarget(destination))
  expect(draft.setLinkTarget({ ...destination, target: 2 })).toHaveProperty('refused', 'changed_since')
  done(draft.setBookmarks({ revision: 1, entries: hierarchy }))
  const saved = done(draft.save()), reopened = done(openPdf(saved))
  expect(done(reopened.bookmarks())).toEqual(hierarchy)
  expect(reopened.links()[0]?.target).toBe(1)
  expect(done(draft.undo())).toBe(3)
  expect(draft.links()[0]?.target).toBe(1)
  expect(draft.bookmarks()).toEqual([])
  expect(done(draft.undo())).toBe(4)
  expect(done(draft.save())).toEqual(bytes)
  done(draft.redo())
  done(draft.redo())
  expect(done(draft.save())).toEqual(saved)
})
it('L09 declines action annotations and malformed PDF link regions or destinations [cap:PD-06]', () => {
  expect(openPdf(linkedPdf(annotation.replace('/Dest [3 0 R /Fit]', '/A << /S /Launch >>')))).toHaveProperty('refused', 'unsupported')
  expect(openPdf(linkedPdf(annotation.replace('10 30 50 60', '50 30 10 60')))).toHaveProperty('refused', 'invalid')
  expect(openPdf(linkedPdf(annotation.replace('3 0 R /Fit', '7 0 R /Fit')))).toHaveProperty('refused', 'invalid')
})
