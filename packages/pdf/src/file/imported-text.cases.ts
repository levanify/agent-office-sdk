export function importSample(mode: 'simple' | 'shared' | 'alias' | 'custom' | 'layered' | 'extra' = 'simple'): Uint8Array {
  const run = 'BT /F1 10 Tf 20 40 Td (BEF) Tj (ORE) Tj ET'
  const body = mode === 'extra' ? run + ' 10 10 20 20 re f' : run
  const widths = Array.from({ length: 95 }, () => '600').join(' ')
  const font = '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [' + widths + '] /FontDescriptor << /Type /FontDescriptor /FontName /Courier /Ascent 800 /Descent -200 >>' + (mode === 'custom' ? ' /ToUnicode 6 0 R' : '') + ' >>'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 200 100] /Resources << /Font << /F1 ' + font + ' >> >> >>',
    '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>',
    '<< /Type /Page /Parent 2 0 R' + (mode === 'shared' ? ' /Contents 5 0 R' : '') + ' >>',
    '<< /Length ' + body.length + (mode === 'layered' ? ' /OC 6 0 R' : '') + ' >>\nstream\n' + body + '\nendstream',
    mode === 'alias' ? '<< /Parts [<< /Preview 5 0 R >>] >>' : '<< >>',
  ]
  let pdf = '%PDF-1.7\n', offsets = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    offsets += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += String(i + 1) + ' 0 obj\n' + object + '\nendobj\n'
  }
  const size = objects.length + 1
  pdf += 'xref\n0 ' + size + '\n' + offsets + 'trailer\n<< /Size ' + size + ' /Root 1 0 R >>\nstartxref\n' + pdf.length + '\n%%EOF\n'
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
