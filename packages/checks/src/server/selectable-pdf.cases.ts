export function selectablePdf() {
  const font =
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [' +
    Array.from({ length: 95 }, () => 600).join(' ') +
    '] /FontDescriptor << /Type /FontDescriptor /FontName /Courier /Ascent 800 /Descent -200 >> >>'
  const stream = (body: string) => '<< /Length ' + body.length + ' >>\nstream\n' + body + '\nendstream'
  const bodies = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [4 0 R 3 0 R] /Count 2 /MediaBox [0 0 200 100] /Resources << /Font << /F1 ' +
      font +
      ' >> >> >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [20 0 100 80] /Contents 6 0 R >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [10 20 110 70] /UserUnit 2 /Rotate 90 /Contents 5 0 R >>',
    stream('BT /F1 10 Tf 30 40 Td (A) Tj (B AB) Tj ET'),
    stream('BT /F1 10 Tf 0 40 Td (ZZ) Tj 30 0 Td (Ab) Tj ET'),
  ]
  let data = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [i, body] of bodies.entries()) {
    rows += String(data.length).padStart(10, '0') + ' 00000 n \n'
    data += String(i + 1) + ' 0 obj\n' + body + '\nendobj\n'
  }
  return Buffer.from(
    data + 'xref\n0 7\n' + rows + 'trailer\n<< /Size 7 /Root 1 0 R >>\nstartxref\n' + data.length + '\n%%EOF\n',
    'latin1',
  )
}
