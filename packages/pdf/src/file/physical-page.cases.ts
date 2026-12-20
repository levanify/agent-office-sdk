import { openPdf } from '../public.ts'

export function physicalPage(unit: number, text = false, literal = false, link = false) {
  return openPdf(pageBytes(unit, text, literal, link))
}

export function pageBytes(unit: number, text: boolean, literal: boolean, link: boolean) {
  const body = text ? 'BT /F1 10 Tf 30 40 Td (A) Tj (B) Tj ET' : '1 0 0 rg 10 20 20 10 re f'
  const font = '<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 66 /Widths [600 500] /FontDescriptor << /Type /FontDescriptor /FontName /Helvetica /Ascent 800 /Descent -200 >> >> >> >>'
  const objects = [
    `<< /Type /Catalog /Pages 2 0 R${literal ? ' /Outlines 6 0 R' : ''} >>`,
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 200 100] >>',
    `<< /Type /Page /Parent 2 0 R /CropBox [10 20 110 70] /Rotate 90 /UserUnit ${unit} /Resources ${text ? font : '<< >>'} /Contents 5 0 R${link ? ' /Annots [' + String(literal ? 8 : 6) + ' 0 R]' : ''} >>`,
    '<< /Type /Page /Parent 2 0 R >>',
    `<< /Length ${body.length} >>\nstream\n${body}\nendstream`,
  ]
  if (literal) objects.push('<< /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>', '<< /Title (Part \\(A\\) \\\\ notes) /Parent 6 0 R /Dest [3 0 R /Fit] >>')
  if (link) objects.push('<< /Type /Annot /Subtype /Link /Rect [10 30 50 60] /Border [0 0 0] /Dest [4 0 R /Fit] >>')
  let pdf = '%PDF-1.7\n', offsets = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    offsets += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += `${i + 1} 0 obj\n${object}\nendobj\n`
  }
  const size = objects.length + 1
  pdf += `xref\n0 ${size}\n${offsets}trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${pdf.length}\n%%EOF\n`
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
