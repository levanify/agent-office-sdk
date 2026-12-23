import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { openPdf, type PdfDraft } from '../public.ts'
import { pageBytes } from './physical-page.cases.ts'
import { openObjects, dictionary, latin } from './objects.ts'

function good<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
interface Rectangle {
  readonly pageId: string
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
}
interface Writer extends PdfDraft {
  readonly formField: (input: {
    readonly name: string
    readonly kind: 'text' | 'checkbox' | 'radio' | 'choice'
    readonly before?: string
    readonly options?: readonly string[]
    readonly required?: boolean
    readonly widgets: readonly Rectangle[]
    readonly revision: number
  }) => number | Refusal
}
it('L09 authors named PDF fields in focus order while retaining links and repeated controls [cap:PD-37] [cap:CMD-PDF-FORM-FIELD]', () => {
  const source = pageBytes(1, false, false, true)
  const read = good(openPdf(source))
  const draft: Writer = good(read.edit('editor', shelfContext()))
  expect(draft).toHaveProperty('formField')
  const first = { pageId: '3 0 R', left: 55, bottom: 42, right: 106, top: 64 }
  const second = { pageId: '4 0 R', left: 5, bottom: 8, right: 110, top: 30 }
  const input = { name: 'Code', kind: 'text', required: true, widgets: [first, second], revision: 0 } as const
  expect(draft.formField({ ...input, widgets: [{ ...first, pageId: '111 0 R' }] })).toHaveProperty('refused', 'deleted')
  expect(draft.formField({ ...input, widgets: [{ ...first, right: 115 }] })).toHaveProperty('refused', 'invalid')
  expect(draft.formField({ ...input, widgets: [first, first] })).toHaveProperty('refused', 'invalid')
  expect(draft.formField({ ...input, kind: 'radio', options: ['A'] })).toHaveProperty('refused', 'invalid')
  expect(draft.save()).toEqual(source)
  expect(draft.formField(input)).toBe(1)
  expect(draft.formField(input)).toBe(1)
  expect(draft.formField({ ...input, name: 'Other' })).toHaveProperty('refused', 'changed_since')
  const once = good(draft.save())
  const field = good(openPdf(once)).fields()[0]
  if (!field) throw Error('Expected a text field')
  const check = {
    kind: 'checkbox',
    name: 'Accept',
    widgets: [{ ...first, bottom: 22, right: 75, top: 39 }],
    revision: 1,
    before: field.fieldId,
  } as const
  expect(draft.formField({ ...check, name: 'Code' })).toHaveProperty('refused', 'invalid')
  expect(draft.formField({ ...check, before: 'f_1234g0R' })).toHaveProperty('refused', 'deleted')
  expect(draft.formField({ ...check, widgets: [first] })).toHaveProperty('refused', 'invalid')
  expect(draft.formField(check)).toBe(2)
  const two = good(draft.save())
  const reopened = good(openPdf(two))
  expect(reopened.pdfLinks()).toEqual(read.pdfLinks())
  expect(reopened.fields()).toMatchObject([
    { name: 'Accept', value: false, widgets: [{ page: 1, tab: 1 }] },
    {
      name: 'Code',
      value: '',
      required: true,
      widgets: [
        { page: 1, tab: 2 },
        { page: 2, tab: 1 },
      ],
    },
  ])
  expect(draft.fill({ fieldId: field.fieldId, value: '', revision: 2 })).toHaveProperty('refused', 'invalid')
  expect(
    draft.formField({
      kind: 'choice',
      name: 'State',
      options: ['New', 'Old'],
      widgets: [{ ...second, bottom: 36, top: 53 }],
      revision: 2,
    }),
  ).toBe(3)
  expect(
    draft.formField({
      kind: 'radio',
      name: 'Size',
      options: ['S', 'M'],
      widgets: [
        { ...second, bottom: 60, right: 25, top: 80 },
        { ...second, left: 40, bottom: 60, right: 60, top: 80 },
      ],
      revision: 3,
    }),
  ).toBe(4)
  const four = good(draft.save())
  const fieldIds = good(openPdf(four)).fields()
  expect(fieldIds.map((f) => f.kind)).toEqual(['checkbox', 'text', 'choice', 'radio'])
  for (const [i, f] of fieldIds.entries()) {
    const value = [true, 'Team', 'Old', 'M'][i]
    if (value === undefined) throw Error('Expected a form answer')
    expect(draft.fill({ fieldId: f.fieldId, value, revision: i + 4 })).toBe(i + 5)
  }
  const answered = good(draft.save())
  const file = good(openObjects(answered))
  for (const widget of field.widgets) {
    const data = good(file.resolve(widget.id))
    const ap = good(dictionary(data.fields.get('/AP'), file.resolve))
    const stream = good(file.resolve(ap.get('/N'))).stream
    if (stream === undefined) throw Error('Expected a normal text appearance')
    expect(latin(stream)).toContain('(Team) Tj')
    expect(latin(stream)).toContain('re S')
  }
  expect(
    good(openPdf(answered))
      .fields()
      .map((f) => f.value),
  ).toEqual([true, 'Team', 'Old', 'M'])
  for (let i = 9; i <= 14; i++) expect(draft.undo()).toBe(i)
  expect(draft.save()).toEqual(two)
  expect(draft.undo()).toBe(15)
  expect(draft.save()).toEqual(once)
  expect(draft.undo()).toBe(16)
  expect(draft.save()).toEqual(source)
  expect(draft.redo()).toBe(17)
  expect(draft.save()).toEqual(once)
})
