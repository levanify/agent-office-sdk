import { readFile } from 'node:fs/promises'
import { loadFonts, pageAsSvg } from '@office/draw'
import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const stream = (body: string, attrs = ''): string => `<< /Length ${body.length} ${attrs} >>\nstream\n${body}\nendstream`
function fixture(second = 'BT ET', kids = '4 0 R 3 0 R', trailer = '', image = 'invalid'): Uint8Array {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Count 2 /Kids [${kids}] /MediaBox [0 0 200 100] >>`,
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Resources << /XObject << /Scan 7 0 R >> >> >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [10 20 190 90] /Rotate 90 /Resources << >> /Contents 5 0 R >>',
    stream('0 0 1 rg 10 20 30 40 re f'),
    stream(second),
    stream(image, '/Type /XObject /Subtype /Image /Filter /DCTDecode /Width 12 /Height 16 /ColorSpace /DeviceRGB /BitsPerComponent 8'),
  ]
  let pdf = '%PDF-1.4\n', rows = '0000000000 65535 f \n'
  for (const [i, body] of objects.entries()) {
    rows += `${String(pdf.length).padStart(10, '0')} 00000 n \n`
    pdf += `${i + 1} 0 obj\n${body}\nendobj\n`
  }
  const xref = pdf.length
  pdf += `xref\n0 8\n${rows}trailer\n<< /Size 8 /Root 1 0 R ${trailer} >>\nstartxref\n${xref}\n%%EOF\n`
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
it('L09 paints only the cited embedded scan and keeps JPEG bytes isolated across reads [cap:PD-01]', async () => {
  const jpeg = Buffer.from('/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAIBAQEBAQIBAQECAgICAgQDAgICAgUEBAMEBgUGBgYFBgYGBwkIBgcJBwYGCAsICQoKCgoKBggLDAsKDAkKCgr/2wBDAQICAgICAgUDAwUKBwYHCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgr/wAARCAAQAAwDASIAAhEBAxEB/8QAFgABAQEAAAAAAAAAAAAAAAAACAcJ/8QAKhAAAAUDAwMCBwAAAAAAAAAAAQIDBAUGBxMIERIUFRcAGAkjJCUyNEP/xAAUAQEAAAAAAAAAAAAAAAAAAAAA/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAwDAQACEQMRAD8A1W1He7PzNM+MvdN2P6fovHHijsv66XPp+/8A3H8+fPP/AEyY/lY/V9slE1bC2ogmdd1NVMvMHYgvIOq3TiSyyaioir07oIdJNjkR5gju3KKYgkAgdURFQ4v1q2utLUepmpZmprI2smHy3R55Go/h01XXb1bZkgUuScYOCN32xQApcZQwlKVE25kjD6WmlyqrnV1ahGsrp1kxm3Ui+WPHrtLUS9FqItiCCWNaMmHTh2RTImqYFDimU6Z0xKTjsooH/9k=', 'base64')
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
