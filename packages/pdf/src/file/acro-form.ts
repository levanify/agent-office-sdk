import { isRefusal, type Refusal } from '@office/core'
import { type FormField, type Widget, sizeFor } from '../model/form-field.ts'
import { dictionary, invalid, reference, unsupported, type Dictionary, type ObjectFile, type Value } from './objects.ts'
import { decode } from './pdf-string.ts'
import { jobFields } from './job-fields.ts'
import type { Sheet } from './page-tree.ts'

interface Located {
  readonly tab: number
  readonly sheet: Sheet
  readonly page: number
}
interface Form {
  readonly widgets: ReadonlySet<string>
  readonly fields: readonly FormField[]
}
const list = (value: Value | undefined) =>
  typeof value === 'object' && value.kind === 'array' ? value.items : undefined
const only = (data: Dictionary, names: readonly string[]) => [...data.keys()].every((key) => names.includes(key))
const visible = (value: string) => /^[\x20-\x7e\xa0-\xff]*$/.test(value)
const id = (value: Value | undefined) => {
  const ref = reference(value)
  return ref !== undefined && /^[1-9][0-9]{0,4} 0 R$/.test(ref) ? ref : undefined
}
const fieldKeys = ['/FT', '/T', '/TU', '/Ff', '/V', '/DV', '/DA', '/MaxLen', '/Opt', '/I', '/Kids'] as const
const widgetKeys = ['/Type', '/Subtype', '/F', '/P', '/Rect', '/AP', '/AS', '/Parent', '/BS', '/Border', '/MK'] as const
function states(file: ObjectFile, data: Dictionary, selected: string) {
  const stream = data.get('/AP')
  if (stream === undefined) return unsupported()
  const ap = dictionary(stream, file.resolve)
  if (isRefusal(ap) || ap.size !== 1) return unsupported()
  const normal = dictionary(ap.get('/N'), file.resolve)
  if (isRefusal(normal) || normal.size !== 2 || !normal.has('/Off')) return unsupported()
  const name = [...normal.keys()].find((n) => n !== '/Off')
  if (name === undefined || name.length > 65) return unsupported()
  for (const ref of normal.values()) {
    const item = file.resolve(ref)
    if (isRefusal(item) || item.stream === undefined || item.fields.get('/Subtype') !== '/Form') return unsupported()
  }
  if (data.get('/AS') !== (selected === name ? name : '/Off')) return invalid()
  return name.slice(1)
}
function control(
  file: ObjectFile,
  id: string,
  owner: Located,
  data: Dictionary,
  button: string | undefined,
): Widget | Refusal {
  const { sheet, page } = owner
  const flags = data.get('/F') ?? 0
  if (
    data.get('/Subtype') !== '/Widget' ||
    (data.has('/Type') && data.get('/Type') !== '/Annot') ||
    (flags !== 0 && flags !== 4)
  )
    return unsupported()
  if (data.has('/P') && data.get('/P') !== sheet.id) return invalid()
  const coords = list(data.get('/Rect'))
  if (coords === undefined || coords.length !== 4) return invalid()
  const [left, bottom, right, top] = coords
  if (
    typeof left !== 'number' ||
    typeof bottom !== 'number' ||
    typeof right !== 'number' ||
    typeof top !== 'number' ||
    left < sheet.left ||
    bottom < sheet.bottom ||
    right > sheet.right ||
    top > sheet.top ||
    right - left < 8 ||
    top - bottom < 8
  )
    return unsupported()
  const border = data.get('/BS')
  const framed = typeof border === 'object' && border.kind === 'dictionary' && border.fields.get('/W') === 1
  const widget = { id, page, pageId: sheet.id, left, bottom, right, top, tab: owner.tab, ...(framed ? { framed } : {}) }
  if (button !== undefined) {
    const on = states(file, data, button)
    return isRefusal(on) ? on : { ...widget, on }
  }
  if (data.has('/AS')) return unsupported()
  if (data.has('/AP')) {
    const ap = dictionary(data.get('/AP'), file.resolve)
    if (isRefusal(ap) || ap.size !== 1) return unsupported()
    const item = file.resolve(ap.get('/N'))
    if (isRefusal(item) || item.stream === undefined || item.fields.get('/Subtype') !== '/Form') return unsupported()
  }
  return widget
}
function terminal(
  file: ObjectFile,
  ref: string,
  data: Dictionary,
  takeOwner: (id: string) => Located | undefined,
): FormField | Refusal {
  const name = decode(data.get('/T'))
  const flags = data.get('/Ff') ?? 0
  if (
    name === undefined ||
    name === '' ||
    !visible(name) ||
    name.includes('.') ||
    typeof flags !== 'number' ||
    !Number.isSafeInteger(flags) ||
    flags < 0 ||
    flags > 131079
  )
    return unsupported()
  const ft = data.get('/FT')
  const kind =
    ft === '/Tx'
      ? 'text'
      : ft === '/Btn'
        ? (flags & 32768) !== 0
          ? 'radio'
          : 'checkbox'
        : ft === '/Ch'
          ? 'choice'
          : undefined
  if (kind === undefined || (flags & ~(7 | (kind === 'choice' ? 131072 : kind === 'radio' ? 49152 : 0))) !== 0)
    return unsupported()
  const maxLength = data.get('/MaxLen') ?? 200
  if (typeof maxLength !== 'number' || !Number.isInteger(maxLength) || maxLength < 1 || maxLength > 200)
    return unsupported()
  const children = data.has('/Kids') ? list(data.get('/Kids')) : [ref]
  if (!children || children.length === 0 || children.length > 128) return unsupported()
  const raw = data.get('/V')
  const button = kind === 'radio' || kind === 'checkbox'
  const selected = button ? (raw ?? '/Off') : ''
  if (typeof selected !== 'string' || (button && !selected.startsWith('/'))) return invalid()
  const widgets: Widget[] = []
  for (const child of children) {
    const widget = id(child)
    if (widget === undefined) return unsupported()
    const owner = takeOwner(widget)
    if (owner === undefined) return invalid()
    const item = file.resolve(widget)
    if (isRefusal(item) || item.stream !== undefined) return invalid()
    if (data.has('/Kids') && (!only(item.fields, widgetKeys) || item.fields.get('/Parent') !== ref))
      return unsupported()
    const read = control(file, widget, owner, item.fields, button ? selected : undefined)
    if (isRefusal(read)) return read
    widgets.push(read)
  }
  const options: string[] = []
  if (kind === 'choice') {
    const available = list(data.get('/Opt'))
    if (!available || available.length === 0 || available.length > 128) return unsupported()
    for (const item of available) {
      const option = decode(item)
      if (option === undefined || option === '' || !visible(option) || options.includes(option)) return unsupported()
      options.push(option)
    }
  } else if (button) {
    for (const { on } of widgets) if (on !== undefined && !options.includes(on)) options.push(on)
    if ((kind === 'checkbox' && options.length !== 1) || (kind === 'radio' && options.length !== widgets.length))
      return unsupported()
    if (selected !== '/Off' && !options.includes(selected.slice(1))) return invalid()
  }
  const value =
    kind === 'checkbox'
      ? selected !== '/Off'
      : kind === 'radio'
        ? selected === '/Off'
          ? ''
          : selected.slice(1)
        : raw === undefined
          ? ''
          : decode(raw)
  if (value === undefined) return unsupported()
  if (typeof value === 'string' && (!visible(value) || value.length > maxLength)) return unsupported()
  if (kind === 'choice' && typeof value === 'string') {
    const index = options.indexOf(value)
    if (value !== '' && index < 0) return invalid()
    if (data.has('/I')) {
      const indices = list(data.get('/I'))
      if (!indices || indices.length !== 1 || indices[0] !== index) return invalid()
    }
  }
  if (!button && typeof value === 'string' && widgets.some((w) => sizeFor(w, value) < 6)) return unsupported()
  return {
    fieldId: 'f_' + ref.replace(' ', 'g').replace(' ', ''),
    name,
    kind,
    value,
    maxLength,
    widgets,
    options,
    readOnly: (flags & 1) !== 0,
    required: (flags & 2) !== 0,
  }
}
export function readForms(pages: readonly Sheet[], file: ObjectFile, input: Value | undefined): Form | Refusal {
  if (input === undefined) return { fields: [], widgets: new Set() }
  const hidden = jobFields(file, pages, input)
  if (!isRefusal(hidden)) return { fields: [], widgets: new Set(hidden.keys()) }
  const form = dictionary(input, file.resolve)
  if (isRefusal(form) || !only(form, ['/Fields', '/DR', '/DA'])) return unsupported()
  const roots = list(form.get('/Fields'))
  if (!roots || roots.length > 512) return unsupported()
  const owners = new Map<string, Located>()
  for (const [index, sheet] of pages.entries()) {
    if (sheet.annotations === undefined) continue
    const annotations = list(sheet.annotations)
    if (!annotations || annotations.length + owners.size > 4096) return unsupported()
    let tab = 0
    for (const item of annotations) {
      const ref = id(item)
      if (ref === undefined || owners.has(ref)) return invalid()
      const itemData = file.resolve(ref)
      if (isRefusal(itemData)) return itemData
      if (itemData.fields.get('/Subtype') === '/Widget') tab++
      owners.set(ref, { sheet, page: index + 1, tab })
    }
  }
  function takeOwner(widget: string) {
    const owner = owners.get(widget)
    owners.delete(widget)
    return owner
  }
  const fields: FormField[] = [],
    names = new Set<string>(),
    widgets = new Set<string>()
  for (const item of roots) {
    const ref = id(item)
    if (ref === undefined) return unsupported()
    const obj = file.resolve(ref)
    if (isRefusal(obj) || obj.stream !== undefined) return invalid()
    const data = obj.fields
    if (data.has('/Parent') || !only(data, data.has('/Kids') ? fieldKeys : [...fieldKeys, ...widgetKeys]))
      return unsupported()
    const field = terminal(file, ref, data, takeOwner)
    if (isRefusal(field)) return field
    if (names.has(field.name)) return invalid()
    names.add(field.name)
    for (const widget of field.widgets) widgets.add(widget.id)
    fields.push(field)
  }
  for (const field of fields) {
    for (const widget of field.widgets) Object.freeze(widget)
    Object.freeze(field.options)
    Object.freeze(field.widgets)
    Object.freeze(field)
  }
  return { fields: Object.freeze(fields), widgets }
}
