export function replacements(last: 'eligible' | 'limited' | 'overlap' = 'eligible'): Uint8Array {
  const widths = Array.from({ length: 95 }, () => '600').join(' ')
  const font = '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [' + widths + '] /FontDescriptor << /Type /FontDescriptor /FontName /Courier /Ascent 800 /Descent -200 >> >>'
  const other = last === 'limited' ? font.replace('/LastChar 126', '/LastChar 66').replace(widths, Array.from({ length: 35 }, () => '600').join(' ')) : font
  const stream = (text: string): string => {
    const body = 'BT /F1 10 Tf 20 40 Td (' + text + ') Tj ET'
    return '<< /Length ' + body.length + ' >>\nstream\n' + body + '\nendstream'
  }
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 200 100] >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 ' + font + ' >> >> /Contents 5 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 ' + other + ' >> >> /Contents 6 0 R >>',
    stream('AB AB ab'), stream(last === 'overlap' ? 'ABABA' : 'AB BA'),
  ]
  let pdf = '%PDF-1.7\n', offsets = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    offsets += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += String(i + 1) + ' 0 obj\n' + object + '\nendobj\n'
  }
  pdf += 'xref\n0 7\n' + offsets + 'trailer\n<< /Size 7 /Root 1 0 R >>\nstartxref\n' + pdf.length + '\n%%EOF\n'
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
