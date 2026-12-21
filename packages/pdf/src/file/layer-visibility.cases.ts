const base = '0 0 1 rg 10 10 20 20 re f'
const first = '/OC /A BDC 1 0 0 rg 40 10 20 20 re f EMC'
const second = '/OC /B BDC 0 1 0 rg 70 10 20 20 re f EMC'
const config = '/BaseState /OFF /ON [5 0 R] /Order [6 0 R 5 0 R] /AS [<< /Event /Print /Category [/Print] /OCGs [5 0 R 6 0 R] >>]'
export function layered({ body = [base, first, second].join(' '), extra = '', order = config, resources = '/A 5 0 R /B 6 0 R', catalog = '' } = {}): Uint8Array {
  const objects = [
    `<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [5 0 R 6 0 R] /D << ${order} ${extra} >> >> ${catalog} >>`,
    '<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 120 80] >>',
    `<< /Type /Page /Parent 2 0 R /Rotate 90 /CropBox [5 5 115 75] /Resources << /Properties << ${resources} >> >> /Contents 4 0 R >>`,
    `<< /Length ${body.length} >>\nstream\n${body}\nendstream`,
    '<< /Type /OCG /Name (Red \\(A\\)) /Usage << /Print << /PrintState /OFF >> >> >>',
    '<< /Type /OCG /Name <FEFF0047007200650065006E> /Usage << /Print << /PrintState /ON >> >> >>',
  ]
  let pdf = '%PDF-1.7\n', rows = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    rows += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += `${i + 1} 0 obj\n${object}\nendobj\n`
  }
  const size = objects.length + 1
  pdf += `xref\n0 ${size}\n${rows}trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${pdf.length}\n%%EOF\n`
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
