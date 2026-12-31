import { isRefusal, placeFrom, refuse, type Recorded, type Refusal } from '@office/core'
import type { IndexedPdfReader } from '@office/pdf'
import { Schema } from 'effect'
import type { ReadAsk, ReadPart } from '../artifacts/served-type.ts'
import { printOfContent } from '../store/together/transaction.ts'

export const formHints =
  'Use object at pdf.fields and follow next. Editors add formField using a unique name, kind text, checkbox, choice or radio, widgets in original PDF units with pageId, left, bottom, right and top, optional required flag, and options for radio and choice. Insert before a fieldId or append. Inspect each one-based widget tab and each fieldId, name, options, readOnly, value and repeated widgets. Editors fill with fieldId and value. Use a boolean for checkboxes, an option for choices or radio buttons and one line for text. Read the current revision before editing.'
export function pagesMark(reader: IndexedPdfReader) {
  const pages = reader.pageIndex({ media: true })
  const fields = reader.fields()
  return printOfContent(fields.length === 0 ? pages : { pages, fields })
}
export function readFields(reader: IndexedPdfReader, ask: ReadAsk): ReadPart | Refusal {
  if (ask.what !== 'object') return refuse('invalid', 'Read PDF fields with object')
  const rows = reader.fields()
  const start = Number(ask.after ?? 0)
  if (ask.after !== undefined && (!/^[1-9][0-9]*$/.test(ask.after) || start >= rows.length))
    return refuse('invalid', 'Use the PDF field continuation')
  const end = Math.min(rows.length, start + ask.limit, start + 24)
  const objects = []
  for (const field of rows.slice(start, end)) {
    const page = field.widgets[0]?.page
    if (page === undefined) return refuse('unsupported', 'Choose a visible PDF field')
    const view = reader.navigate({ page, zoom: 1 })
    if (isRefusal(view)) return view
    objects.push({
      id: field.fieldId,
      kind: 'field',
      place: 'pdf.fields',
      text: field.name,
      pdf: { page, width: view.frame.width, height: view.frame.height, matrix: view.matrix, warnings: [], field },
    })
  }
  return {
    objects,
    marks: new Map([[placeFrom('pdfPages'), pagesMark(reader)]]),
    ...(end < rows.length ? { next: String(end) } : {}),
  }
}
const filled = Schema.Struct({ fieldId: Schema.String })
export function formSummary(reader: IndexedPdfReader, recorded: Recorded) {
  const fields = reader.fields()
  return recorded.edits.flatMap((item) => {
    if (item.edit === 'formField')
      return [
        {
          place: placeFrom('pdfPages'),
          shownAt: placeFrom('pdf.fields'),
          text:
            'Added PDF field ' + Schema.decodeUnknownSync(Schema.Struct({ name: Schema.String }))(item.recorded).name,
          wrote: true as const,
        },
      ]
    if (item.edit !== 'fill') return []
    const { fieldId } = Schema.decodeUnknownSync(filled)(item.recorded)
    const field = fields.find((f) => f.fieldId === fieldId)
    if (field === undefined) return []
    return [
      {
        place: placeFrom(fieldId),
        shownAt: placeFrom('pdf.fields'),
        text: 'Filled PDF field ' + field.name,
        wrote: true as const,
      },
    ]
  })
}
export function formDifferences(before: IndexedPdfReader, after: IndexedPdfReader) {
  const prior = new Map(before.fields().map((f) => [f.fieldId, f]))
  const changes = []
  const place = placeFrom('pdf.fields')
  for (const field of after.fields()) {
    const earlier = prior.get(field.fieldId)
    prior.delete(field.fieldId)
    if (earlier === undefined) changes.push({ place, category: 'formField', detail: 'Added PDF field ' + field.name })
    else if (earlier.value !== field.value)
      changes.push({ place, category: 'fill', detail: 'Updated PDF field ' + field.name })
  }
  for (const removed of prior.values())
    changes.push({ place, category: 'formField', detail: 'Removed PDF field ' + removed.name })
  return changes
}
