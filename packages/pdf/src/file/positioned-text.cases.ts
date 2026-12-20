export function plan(mode: 'empty' | 'written' | 'mismatch' | 'shared' = 'empty'): Uint8Array {
  const text = mode !== 'empty'
  const font = '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [' + Array.from({ length: 95 }, () => '600').join(' ') + '] /FontDescriptor << /Type /FontDescriptor /FontName /Courier /Flags 33 /FontBBox [-23 -250 715 805] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 562 /StemV 51 >> >>'
  const story = ` /AOBox [12 10 30 22 10] /Resources << /Font << /AO ${font} >> >> /Contents 5 0 R`
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 200 100] >>',
    `<< /Type /Page /Parent 2 0 R${mode === 'shared' ? story : ''} >>`,
    `<< /Type /Page /Parent 2 0 R${text ? story : ''} >>`,
  ]
  if (text) {
    const body = `BT /AO 10 Tf 12 ${mode === 'mismatch' ? 80 : 82} Td (Alpha) Tj 0 -12 Td (Beta) Tj ET`
    objects.push(`<< /Length ${body.length} >>\nstream\n${body}\nendstream`)
  }
  let pdf = '%PDF-1.7\n', offsets = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    offsets += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += `${i + 1} 0 obj\n${object}\nendobj\n`
  }
  const size = objects.length + 1
  pdf += `xref\n0 ${size}\n${offsets}trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${pdf.length}\n%%EOF\n`
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
