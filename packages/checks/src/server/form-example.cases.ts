export function formExample() {
  const fields = [
    '<< /Type /Catalog /Pages 2 0 R /AcroForm 10 0 R >>',
    '<< /Type /Pages /MediaBox [0 0 400 320] /Count 2 /Kids [3 0 R 4 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Annots [6 0 R 8 0 R 9 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Annots [7 0 R] /Rotate 90 >>',
    '<< /FT /Tx /T (Customer) /V (Original) /MaxLen 30 /Kids [6 0 R 7 0 R] >>',
    '<< /Subtype /Widget /Parent 5 0 R /P 3 0 R /Rect [25 200 290 226] /F 4 >>',
    '<< /Subtype /Widget /Parent 5 0 R /P 4 0 R /Rect [50 100 320 128] /F 4 >>',
    '<< /Subtype /Widget /FT /Ch /T (Priority) /Ff 131072 /Opt [(Low) (Medium) (High)] /V (Medium) /P 3 0 R /F 4 /Rect [25 150 175 180] >>',
    '<< /Subtype /Widget /FT /Tx /T (Status) /Ff 1 /V (Final) /P 3 0 R /F 4 /Rect [25 80 175 110] >>',
    '<< /Fields [5 0 R 8 0 R 9 0 R] /DR << /Font << /F1 11 0 R >> >> /DA (/F1 12 Tf 0 g) >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>',
  ]
  let body = '%PDF-1.7\n',
    xref = '0000000000 65535 f \n'
  for (const [i, item] of fields.entries()) {
    xref += String(body.length).padStart(10, '0') + ' 00000 n \n'
    body += String(i + 1) + ' 0 obj\n' + item + '\nendobj\n'
  }
  return Buffer.from(
    body + 'xref\n0 12\n' + xref + 'trailer\n<< /Size 12 /Root 1 0 R >>\nstartxref\n' + body.length + '\n%%EOF\n',
    'latin1',
  )
}
