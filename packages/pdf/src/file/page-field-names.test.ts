import { isRefusal, type Refusal } from '@office/core'
import { expect, it } from 'vitest'
import { openPdf, pdf } from '../public.ts'

function good<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
function named(value: string, visible = false) {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] >> /Dests << /Summary [4 0 R /Fit] >> >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 300 200] >>',
    '<< /Type /Page /Parent 2 0 R /Annots [5 0 R 6 0 R] >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Annot /Subtype /Widget /P 3 0 R /F ' +
      (visible ? '4' : '2') +
      ' /Ff 1 /FT /Tx /T (Account) /V (' +
      value +
      ') /Rect [10 10 50 30] >>',
    '<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [100 20 160 40] /Dest /Summary >>',
  ]
  let body = '%PDF-1.7\n',
    offsets = '0000000000 65535 f \n'
  for (const [i, item] of objects.entries()) {
    offsets += String(body.length).padStart(10, '0') + ' 00000 n \n'
    body += String(i + 1) + ' 0 obj\n' + item + '\nendobj\n'
  }
  return Buffer.from(
    body + 'xref\n0 7\n' + offsets + 'trailer\n<< /Size 7 /Root 1 0 R >>\nstartxref\n' + body.length + '\n%%EOF\n',
    'latin1',
  )
}

it('L09 distinguishes colliding PDF fields and named destinations while omitting unrelated fields on split [cap:PD-23] [cap:PD-24] [cap:ACTION-DOWNLOAD]', () => {
  const first = named('SourceA'),
    second = named('SourceB')
  const joined = good(pdf.combine([{ bytes: first }, { bytes: second }]))
  const doc = good(openPdf(joined.bytes))
  expect(doc.count).toBe(4)
  expect(doc.namedDestinations()).toEqual([
    { name: 'Summary', page: 2 },
    { name: 'Summary_2', page: 4 },
  ])
  expect(doc.pdfLinks().map((item) => item.destination)).toEqual([
    { kind: 'named', name: 'Summary', page: 2 },
    { kind: 'named', name: 'Summary_2', page: 4 },
  ])
  const text = Buffer.from(joined.bytes).toString('latin1')
  expect(text).toContain('/T (Account)')
  expect(text).toContain('/T (Account_2)')
  const third = good(doc.pageIndex())[2]
  if (!third) throw Error('Missing joined page')
  const [part] = good(pdf.split(joined.bytes, [[third.id]]))
  if (!part) throw Error('Missing output')
  const raw = Buffer.from(part.bytes).toString('latin1')
  expect(raw).toContain('(SourceB)')
  expect(raw).not.toContain('SourceA')
  expect(raw).not.toContain('Summary')
  expect(good(openPdf(part.bytes)).pdfLinks()).toEqual([])
  expect(pdf.combine([{ bytes: first }, { bytes: named('Visible', true) }])).toHaveProperty('refused', 'unsupported')
})
