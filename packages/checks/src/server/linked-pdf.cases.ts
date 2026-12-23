export function linkedPdf() {
  const bodies = [
    '<< /Type /Catalog /Pages 2 0 R /Outlines 6 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 180 220] >>',
    '<< /Type /Page /Parent 2 0 R /Rotate 90 /CropBox [10 20 110 70] /UserUnit 2 /Annots [8 0 R 9 0 R 10 0 R] >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Page /Parent 2 0 R >>',
    '<< /Type /Outlines /First 7 0 R /Last 7 0 R /Count 1 >>',
    '<< /Title (Appendix) /Parent 6 0 R /Dest [5 0 R /Fit] >>',
    '<< /Type /Annot /Subtype /Link /Rect [20 30 50 60] /Border [0 0 0] /Dest [4 0 R /Fit] >>',
    '<< /Type /Annot /Subtype /Link /Rect [120 30 160 60] /Border [0 0 0] /Dest [4 0 R /Fit] >>',
    '<< /Type /Annot /Subtype /Link /Rect [5 25 15 30] /Border [0 0 0] /Dest [5 0 R /Fit] >>',
  ]
  let data = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [i, body] of bodies.entries()) {
    rows += String(data.length).padStart(10, '0') + ' 00000 n \n'
    data += String(i + 1) + ' 0 obj\n' + body + '\nendobj\n'
  }
  return Buffer.from(
    data + 'xref\n0 11\n' + rows + 'trailer\n<< /Size 11 /Root 1 0 R >>\nstartxref\n' + data.length + '\n%%EOF\n',
    'latin1',
  )
}
