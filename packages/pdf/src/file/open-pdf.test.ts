import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const stream = (body: string, attrs = ''): string => `<< /Length ${body.length} ${attrs} >>\nstream\n${body}\nendstream`
function fixture(second = 'BT ET', kids = '4 0 R 3 0 R', trailer = ''): Uint8Array {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Count 2 /Kids [${kids}] /MediaBox [0 0 200 100] >>`,
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Resources << /XObject << /Scan 7 0 R >> >> >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [10 20 190 90] /Rotate 90 /Resources << >> /Contents 5 0 R >>',
    stream('0 0 1 rg 10 20 30 40 re f'),
    stream(second),
    stream('invalid', '/Type /XObject /Subtype /Image /Filter /DCTDecode /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8'),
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
