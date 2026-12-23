export function layeredPdf() {
  const art =
    '/OC /Proof BDC 1 0 0 rg 10 10 40 40 re f EMC /OC /Detail BDC 0 1 0 rg 60 10 40 40 re f EMC /OC /Stamp BDC 0 0 1 rg 20 60 80 10 re f EMC'
  const groups = '[5 0 R 6 0 R 7 0 R]'
  const bodies = [
    '<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs ' +
      groups +
      ' /D << /Order ' +
      groups +
      ' /BaseState /ON /OFF [6 0 R] /Locked [7 0 R] /AS [<< /Event /Print /Category [/Print] /OCGs ' +
      groups +
      ' >>] >> >> >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 120 80] >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /Properties << /Proof 5 0 R /Detail 6 0 R /Stamp 7 0 R >> >> /Contents 4 0 R >>',
    '<< /Length ' + art.length + ' >>\nstream\n' + art + '\nendstream',
    '<< /Type /OCG /Name (Proof) /Usage << /Print << /PrintState /OFF >> >> >>',
    '<< /Type /OCG /Name (Detail) /Usage << /Print << /PrintState /ON >> >> >>',
    '<< /Type /OCG /Name (Stamp) /Usage << /Print << /PrintState /ON >> >> >>',
  ]
  let data = '%PDF-1.7\n',
    rows = '0000000000 65535 f \n'
  for (const [index, body] of bodies.entries()) {
    rows += String(data.length).padStart(10, '0') + ' 00000 n \n'
    data += String(index + 1) + ' 0 obj\n' + body + '\nendobj\n'
  }
  return Buffer.from(
    data + 'xref\n0 8\n' + rows + 'trailer\n<< /Size 8 /Root 1 0 R >>\nstartxref\n' + data.length + '\n%%EOF\n',
    'latin1',
  )
}
