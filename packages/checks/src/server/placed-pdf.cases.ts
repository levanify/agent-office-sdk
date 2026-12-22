import { openPdf } from '@office/pdf'
import { isRefusal } from '@office/core'
import { mixedPdf } from './mixed-pdf.cases.ts'

export function placedPdf() {
  const pdf = openPdf(mixedPdf())
  if (isRefusal(pdf)) throw Error(pdf.message)
  const scan = pdf.render({ page: 2 })
  if (isRefusal(scan)) throw Error(scan.message)
  const bytes = scan.media.values().next().value?.bytes
  if (bytes === undefined) throw Error('Expected the fixture scan')
  const first = 'q 60 0 0 20 50 70 cm /i_A Do Q'
  const second = 'q 60 0 0 20 40 50 cm /i_B Do Q'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 220 140] >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [10 20 210 120] /Rotate 90 /AOImages [[/i_A 40 30 60 20]] /Resources << /XObject << /i_A 7 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [0 0 200 100] /AOImages [[/i_B 40 30 60 20]] /Resources << /XObject << /i_B 7 0 R >> >> /Contents 6 0 R >>',
    ...[first, second].map((body) => '<< /Length ' + body.length + ' >>\nstream\n' + body + '\nendstream'),
    '<< /Type /XObject /Subtype /Image /Filter /DCTDecode /Width 12 /Height 16 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length ' +
      bytes.length +
      ' >>\nstream\n' +
      Buffer.from(bytes).toString('latin1') +
      '\nendstream',
  ]
  let data = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    rows += String(data.length).padStart(10, '0') + ' 00000 n \n'
    data += String(i + 1) + ' 0 obj\n' + object + '\nendobj\n'
  }
  return Buffer.from(
    data + 'xref\n0 8\n' + rows + 'trailer\n<< /Size 8 /Root 1 0 R >>\nstartxref\n' + data.length + '\n%%EOF\n',
    'latin1',
  )
}
