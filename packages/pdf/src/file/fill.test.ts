import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type PdfDraft, type PdfReader } from '../public.ts'
import { dictionary, latin, openObjects } from './objects.ts'
import { decode } from './pdf-string.ts'

function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}

function shown(bytes: Uint8Array, id: string) {
  const file = good(openObjects(bytes))
  const widget = good(file.resolve(id))
  const ap = good(dictionary(widget.fields.get('/AP'), file.resolve))
  const appearance = good(file.resolve(ap.get('/N')))
  if (appearance.stream === undefined) throw Error('Missing widget appearance')
  return latin(appearance.stream)
}
interface Reader extends PdfReader {
  readonly fields: () => readonly { readonly value: string | boolean }[]
}
interface Writer extends PdfDraft {
  readonly fill: (input: {
    readonly fieldId: string
    readonly value: string | boolean
    readonly revision: number
  }) => number | Refusal
}
it('L09 updates the parent value and every visible widget without changing another field sharing an appearance [cap:PD-36] [cap:CMD-PDF-FILL]', () => {
  const original = formFile()
  const result = openPdf(original)
  expect(result).toHaveProperty('fields')
  const reader: Reader = good(result)
  expect(reader.fields()).toMatchObject([
    { fieldId: 'f_5g0R', name: 'Customer', kind: 'text', value: 'Before', widgets: [{ page: 1 }, { page: 2 }] },
    { fieldId: 'f_8g0R', kind: 'choice', value: 'East', options: ['East', 'West'] },
    { fieldId: 'f_9g0R', kind: 'checkbox', value: false },
    { fieldId: 'f_10g0R', kind: 'radio', value: 'Large' },
    { fieldId: 'f_13g0R', readOnly: true, value: 'Before' },
  ])
  const draft: Writer = good(reader.edit('editor', shelfContext()))
  const first = { fieldId: 'f_5g0R', value: 'After', revision: 0 }
  expect(draft.fill({ ...first, fieldId: 'f_90g0R' })).toHaveProperty('refused', 'deleted')
  expect(draft.fill({ ...first, fieldId: 'f_13g0R' })).toHaveProperty('refused', 'not_allowed')
  expect(draft.fill({ ...first, fieldId: 'f_8g0R' })).toHaveProperty('refused', 'invalid')
  expect(draft.fill({ ...first, value: true })).toHaveProperty('refused', 'invalid')
  expect(draft.fill({ ...first, value: 'x'.repeat(21) })).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(original)
  expect(draft.fill(first)).toBe(1)
  expect(draft.fill(first)).toBe(1)
  expect(draft.fill({ ...first, value: 'Conflict' })).toHaveProperty('refused', 'changed_since')
  const bytes = good(draft.save())
  expect(decode(good(good(openObjects(bytes)).resolve('5 0 R')).fields.get('/V'))).toBe('After')
  for (const widget of ['6 0 R', '7 0 R']) expect(shown(bytes, widget)).toContain('(After)')
  expect(shown(bytes, '13 0 R')).toContain('(Before)')
  expect(draft.fill({ fieldId: 'f_8g0R', value: 'West', revision: 1 })).toBe(2)
  expect(draft.fill({ fieldId: 'f_9g0R', value: true, revision: 2 })).toBe(3)
  expect(draft.fill({ fieldId: 'f_10g0R', value: 'Small', revision: 3 })).toBe(4)
  const after = good(draft.save())
  const file = good(openObjects(after))
  expect(shown(after, '8 0 R')).toContain('(West)')
  expect(good(file.resolve('9 0 R')).fields.get('/AS')).toBe('/Yes')
  expect(good(file.resolve('11 0 R')).fields.get('/AS')).toBe('/Small')
  expect(good(file.resolve('12 0 R')).fields.get('/AS')).toBe('/Off')
  const reopened: Reader = good(openPdf(after))
  expect(reopened.fields().map((field) => field.value)).toEqual(['After', 'West', true, 'Small', 'Before'])
  expect(draft.undo()).toBe(5)
  expect(draft.undo()).toBe(6)
  expect(draft.undo()).toBe(7)
  expect(draft.save()).toEqual(bytes)
  expect(draft.undo()).toBe(8)
  expect(draft.save()).toEqual(original)
  expect(draft.redo()).toBe(9)
  expect(draft.save()).toEqual(bytes)
  expect(openPdf(formFile('/AA << /K << /S /JavaScript /JS (ignored) >> >>'))).toHaveProperty('refused', 'unsupported')
})
function appearance(width: number, body: string) {
  return `<< /Type /XObject /Subtype /Form /BBox [0 0 ${width} 20] /Resources << /Font << /F1 18 0 R >> >> /Length ${body.length} >>\nstream\n${body}\nendstream`
}
function formFile(extra = '') {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R 8 0 R 9 0 R 10 0 R 13 0 R] /DR << /Font << /F1 18 0 R >> >> /DA (/F1 11 Tf 0 g) >> >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] /MediaBox [0 0 320 240] >>',
    '<< /Type /Page /Parent 2 0 R /Annots [6 0 R 8 0 R 9 0 R 11 0 R 12 0 R 13 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Annots [7 0 R] >>',
    `<< /FT /Tx /T (Customer) /V (Before) /Kids [6 0 R 7 0 R] /MaxLen 20 ${extra} >>`,
    '<< /Type /Annot /Subtype /Widget /Parent 5 0 R /P 3 0 R /F 4 /Rect [20 190 200 210] /AP << /N 14 0 R >> >>',
    '<< /Type /Annot /Subtype /Widget /Parent 5 0 R /P 4 0 R /F 4 /Rect [60 80 240 100] /AP << /N 14 0 R >> >>',
    '<< /Type /Annot /Subtype /Widget /FT /Ch /Ff 131072 /T (Team) /V (East) /Opt [(East) (West)] /P 3 0 R /F 4 /Rect [20 150 200 170] /AP << /N 15 0 R >> >>',
    '<< /Type /Annot /Subtype /Widget /FT /Btn /T (Agreed) /V /Off /AS /Off /P 3 0 R /F 4 /Rect [20 110 40 130] /AP << /N << /Off 16 0 R /Yes 17 0 R >> >> >>',
    '<< /FT /Btn /Ff 32768 /T (Size) /V /Large /Kids [11 0 R 12 0 R] >>',
    '<< /Type /Annot /Subtype /Widget /Parent 10 0 R /AS /Off /P 3 0 R /F 4 /Rect [20 70 40 90] /AP << /N << /Off 16 0 R /Small 17 0 R >> >> >>',
    '<< /Type /Annot /Subtype /Widget /Parent 10 0 R /AS /Large /P 3 0 R /F 4 /Rect [60 70 80 90] /AP << /N << /Off 16 0 R /Large 17 0 R >> >> >>',
    '<< /Type /Annot /Subtype /Widget /FT /Tx /Ff 1 /T (Status) /V (Before) /P 3 0 R /F 4 /Rect [20 20 200 40] /AP << /N 14 0 R >> >>',
    appearance(180, 'BT /F1 11 Tf 3 5 Td (Before) Tj ET'),
    appearance(180, 'BT /F1 11 Tf 3 5 Td (East) Tj ET'),
    appearance(20, '1 1 18 18 re S'),
    appearance(20, '1 1 18 18 re S 3 3 m 17 17 l 3 17 m 17 3 l S'),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>',
  ]
  let pdf = '%PDF-1.7\n',
    offsets = '0000000000 65535 f \n'
  for (const [i, object] of objects.entries()) {
    offsets += String(pdf.length).padStart(10, '0') + ' 00000 n \n'
    pdf += `${i + 1} 0 obj\n${object}\nendobj\n`
  }
  const size = objects.length + 1
  pdf += `xref\n0 ${size}\n${offsets}trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${pdf.length}\n%%EOF\n`
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
