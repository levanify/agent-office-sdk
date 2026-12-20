import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function imported(flags: string) {
  const body = 'BT /F1 10 Tf 30 40 Td (AB) Tj ET'
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 200 100] >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /FirstChar 65 /LastChar 66 /Widths [600 600] /FontDescriptor << /Type /FontDescriptor /FontName /Courier /Ascent 800 /Descent -200 /Flags ' + flags + ' >> >>',
    '<< /Length ' + body.length + ' >>\nstream\n' + body + '\nendstream',
  ]
  let pdf = '%PDF-1.7\n', offsets = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    offsets += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += String(i + 1) + ' 0 obj\n' + object + '\nendobj\n'
  }
  pdf += 'xref\n0 6\n' + offsets + 'trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n' + pdf.length + '\n%%EOF\n'
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
it('L09 does not offer symbolic or contradictory PDF font mappings as ordinary editable letters [cap:PD-11]', () => {
  for (const flags of ['4', '36', '32.5', '/Unknown']) {
    const bytes = imported(flags), editor = done(done(openPdf(bytes)).edit('editor', shelfContext()))
    expect(editor.editableText()).toEqual([])
    expect(editor.editText({ revision: 0, runId: 'r_5g0R', start: 0, end: 2, replacement: 'BA' })).toHaveProperty('refused')
    expect(editor.save()).toEqual(bytes)
  }
  const reader = done(openPdf(imported('33'))), draft = done(reader.edit('editor', shelfContext()))
  expect(draft.editableText()[0]).toMatchObject({ text: 'AB', font: 'Courier' })
  expect(draft.editText({ revision: 0, runId: 'r_5g0R', start: 0, end: 2, replacement: 'BA' })).toBe(1)
  expect(done(done(openPdf(done(draft.save()))).search({ query: 'BA' }))).toHaveLength(1)
})
