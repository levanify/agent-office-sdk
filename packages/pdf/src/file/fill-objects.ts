import { isRefusal, refuse } from '@office/core'
import { answerProblem, sizeFor, type FillChange, type Widget } from '../model/form-field.ts'
import { readForms } from './acro-form.ts'
import { literal } from './inserted-pages.ts'
import { encode } from './pdf-string.ts'
import { invalid, unsupported, reference, dictionary, type ObjectFile, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'

export function appearance(widget: Pick<Widget, 'left' | 'right' | 'top' | 'bottom' | 'framed'>, text: string) {
  const width = widget.right - widget.left,
    height = widget.top - widget.bottom,
    size = sizeFor(widget, text)
  const escaped = text
    .replaceAll(/[()\\]/g, '\\$&')
    .replaceAll(/[\xA0-\xFF]/g, (ch) => '\\' + ch.charCodeAt(0).toString(8))
  const border = widget.framed ? `1 1 ${width - 2} ${height - 2} re S ` : ''
  const body = `q ${border}0 0 ${width} ${height} re W n BT /F1 ${size} Tf 0 g 3 ${Math.floor((height - size) / 2) + 2} Td (${escaped}) Tj ET Q`
  return `<< /Type /XObject /Subtype /Form /BBox [0 0 ${width} ${height}] /Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >> >> >> /Length ${body.length} >>\nstream\n${body}\nendstream`
}
function references(file: ObjectFile) {
  const counts = new Map<string, number>()
  function visit(value: Value) {
    if (typeof value === 'object') {
      for (const item of value.kind === 'array' ? value.items : value.fields.values()) visit(item)
    } else {
      const ref = reference(value)
      if (ref !== undefined) counts.set(ref, (counts.get(ref) ?? 0) + 1)
    }
  }
  for (let n = 1; n <= file.count; n++) {
    if (file.free.has(n)) continue
    const item = file.resolve(n + ' 0 R')
    if (isRefusal(item)) return item
    for (const value of item.fields.values()) visit(value)
  }
  return counts
}
export function fillEntries(file: ObjectFile, pages: readonly Sheet[], change: FillChange) {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const form = readForms(pages, file, catalog.fields.get('/AcroForm'))
  if (isRefusal(form)) return form
  const field = form.fields.find((f) => f.fieldId === change.fieldId)
  if (!field) return refuse('deleted', 'Choose a current PDF field')
  if (field.value !== change.before) return refuse('changed_since', 'Read the current PDF answer')
  const issue = answerProblem(field, change.after)
  if (issue !== undefined) return issue
  const entries = new Map<number, Uint8Array>()
  if (change.before === change.after) return entries
  const fieldRef = field.fieldId.slice(2, -1).replace('g', ' ') + ' R'
  const root = file.resolve(fieldRef)
  if (isRefusal(root)) return root
  const data = new Map(root.fields)
  const counts = references(file)
  if (isRefusal(counts)) return counts
  let number = file.count
  const named =
    field.kind === 'radio'
      ? change.after
      : field.kind === 'checkbox'
        ? change.after === true
          ? field.options[0]
          : 'Off'
        : undefined
  data.set(
    '/V',
    named === undefined ? (change.after === '' ? '()' : encode(String(change.after))) : '/' + String(named),
  )
  if (field.kind === 'choice' && data.has('/I'))
    data.set('/I', { kind: 'array', items: [field.options.indexOf(String(change.after))] })
  function write(ref: string, body: string) {
    entries.set(
      Number.parseInt(ref, 10),
      Uint8Array.from(ref.slice(0, -1) + 'obj\n' + body + '\nendobj', (c) => c.charCodeAt(0)),
    )
  }
  for (const widget of field.widgets) {
    const item = file.resolve(widget.id)
    if (isRefusal(item)) return item
    const fields = widget.id === fieldRef ? data : new Map(item.fields)
    if (named !== undefined) {
      fields.set('/AS', widget.on === named ? '/' + String(named) : '/Off')
    } else {
      const ap = fields.get('/AP')
      const direct = typeof ap === 'object' && ap.kind === 'dictionary' ? dictionary(ap, file.resolve) : undefined
      const prior = direct === undefined || isRefusal(direct) ? undefined : reference(direct.get('/N'))
      const target = prior !== undefined && counts.get(prior) === 1 ? prior : String(++number) + ' 0 R'
      if (number > 50000) return unsupported()
      write(target, appearance(widget, String(change.after)))
      fields.set('/AP', { kind: 'dictionary', fields: new Map([['/N', target]]) })
    }
    if (widget.id !== fieldRef) {
      const content = literal({ kind: 'dictionary', fields })
      if (content === undefined) return unsupported()
      write(widget.id, content)
    }
  }
  const content = literal({ kind: 'dictionary', fields: data })
  if (content === undefined) return invalid()
  write(fieldRef, content)
  return entries
}
