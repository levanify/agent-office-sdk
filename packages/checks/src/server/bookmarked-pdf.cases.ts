export function bookmarkedPdf() {
  const bodies = [
    '<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 180 220] >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count 1 >>',
    '<< /Title (Sales \\(US\\)) /Parent 5 0 R /Dest [4 0 R /Fit] >>',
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
