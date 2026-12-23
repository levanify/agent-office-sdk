export function importedPdf() {
  const font =
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [' +
    Array.from({ length: 95 }, () => 600).join(' ') +
    '] /FontDescriptor << /Type /FontDescriptor /FontName /Courier /Ascent 800 /Descent -200 >> >>'
  const stream = (content: string) => '<< /Length ' + content.length + ' >>\nstream\n' + content + '\nendstream'
  const pages = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 200 100] /Resources << /Font << /F1 ' +
      font +
      ' >> >> >>',
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 7 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 8 0 R /CropBox [70 0 200 100] >>',
    stream('BT /F1 10 Tf 20 40 Td (A) Tj (B AB ab) Tj ET'),
    stream('BT /F1 10 Tf 20 40 Td (AB BA) Tj ET'),
    stream('BT /F1 10 Tf 20 40 Td (SECRET) Tj ET'),
  ]
  let pdf = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [i, body] of pages.entries()) {
    rows += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += String(i + 1) + ' 0 obj\n' + body + '\nendobj\n'
  }
  return Buffer.from(
    pdf + 'xref\n0 9\n' + rows + 'trailer\n<< /Size 9 /Root 1 0 R >>\nstartxref\n' + pdf.length + '\n%%EOF\n',
    'latin1',
  )
}
