export function storyPdf() {
  const art = '1 0 0 rg 12 10 35 40 re f'
  const bodies = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 200 100] >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>',
    '<< /Length ' + art.length + ' >>\nstream\n' + art + '\nendstream',
  ]
  let data = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [index, body] of bodies.entries()) {
    rows += String(data.length).padStart(10, '0') + ' 00000 n \n'
    data += String(index + 1) + ' 0 obj\n' + body + '\nendobj\n'
  }
  return Buffer.from(
    data + 'xref\n0 6\n' + rows + 'trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n' + data.length + '\n%%EOF\n',
    'latin1',
  )
}
