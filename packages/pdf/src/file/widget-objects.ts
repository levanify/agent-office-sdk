import { isRefusal, refuse, type Refusal } from '@office/core'
import { type Design, validateDesign } from '../model/widget-design.ts'
import { readForms } from './acro-form.ts'
import { appearance } from './fill-objects.ts'
import { dictionary, invalid, reference, unsupported, type Dictionary, type ObjectFile, type Value } from './objects.ts'
import { literal } from './inserted-pages.ts'
import type { Sheet } from './page-tree.ts'

type Box = Design['widgets'][number]
const group = (fields: Dictionary): Value => ({ kind: 'dictionary', fields })
const packed = (items: readonly Value[]): Value => ({ kind: 'array', items })
function button(box: Box, checked: boolean) {
  const width = box.right - box.left,
    height = box.top - box.bottom
  const lines = checked ? ` 3 3 m ${width - 3} ${height - 3} l 3 ${height - 3} m ${width - 3} 3 l S` : ''
  const data = `1 1 ${width - 2} ${height - 2} re S${lines}`
  return `<< /Type /XObject /Subtype /Form /BBox [0 0 ${width} ${height}] /Resources << >> /Length ${data.length} >>\nstream\n${data}\nendstream`
}
function fontName(file: ObjectFile, form: Dictionary): { readonly name: string; readonly resources: Value } | Refusal {
  const dr = form.get('/DR')
  const found = dr === undefined ? new Map<string, Value>() : dictionary(dr, file.resolve)
  if (isRefusal(found)) return found
  const resources = new Map(found)
  const fonts = resources.get('/Font')
  const existing = fonts === undefined ? new Map<string, Value>() : dictionary(fonts, file.resolve)
  if (isRefusal(existing)) return existing
  const updated = new Map(existing)
  let i = 0
  while (updated.has('/Form' + i)) i++
  const name = '/Form' + i
  updated.set(
    name,
    group(
      new Map([
        ['/Type', '/Font'],
        ['/Subtype', '/Type1'],
        ['/BaseFont', '/Courier'],
        ['/Encoding', '/WinAnsiEncoding'],
      ]),
    ),
  )
  resources.set('/Font', group(updated))
  return { name, resources: group(resources) }
}
export function authorWidgets(
  file: ObjectFile,
  pages: readonly Sheet[],
  design: Design,
  orderPage: (fields: Dictionary) => Dictionary,
) {
  const root = file.resolve(file.root)
  if (isRefusal(root)) return root
  const input = root.fields.get('/AcroForm')
  const prior = readForms(pages, file, input)
  if (isRefusal(prior)) return prior
  if (prior.fields.length === 0 && prior.widgets.size > 0) return unsupported()
  const problem = validateDesign(prior.fields, design)
  if (problem) return problem
  const current = input === undefined ? new Map<string, Value>() : dictionary(input, file.resolve)
  if (isRefusal(current)) return current
  const form = new Map(current)
  const annotations = new Map<string, string[]>()
  const index =
    design.before === null ? prior.fields.length : prior.fields.findIndex((field) => field.fieldId === design.before)
  const successors = new Set(prior.fields.slice(index).flatMap((field) => field.widgets.map((w) => w.id)))
  const first = file.count + 1
  const owner = first + ' 0 R'
  const entries = new Map<number, Uint8Array>()
  function write(ref: string, body: string) {
    entries.set(
      Number.parseInt(ref, 10),
      Uint8Array.from(ref.slice(0, -1) + 'obj\n' + body + '\nendobj', (c) => c.charCodeAt(0)),
    )
  }
  let next = first + 1
  const children: string[] = []
  const { kind, options } = design
  const choice = kind === 'choice'
  const flags = (design.required ? 2 : 0) + (choice ? 131072 : kind === 'radio' ? 32768 : 0)
  const buttons = kind === 'checkbox' || kind === 'radio'
  let font = ''
  if (!buttons) {
    const family = fontName(file, form)
    if (isRefusal(family)) return family
    form.set('/DR', family.resources)
    font = family.name
  }
  for (const [position, box] of design.widgets.entries()) {
    const page = pages.find((p) => p.id === box.pageId)
    if (!page) return refuse('deleted', 'Choose a current PDF page for every widget')
    if (box.left < page.left || box.right > page.right || box.bottom < page.bottom || box.top > page.top)
      return refuse('invalid', 'Place each widget inside the visible page')
    const id = next++ + ' 0 R'
    children.push(id)
    const pageWidgets = annotations.get(page.id) ?? []
    pageWidgets.push(id)
    annotations.set(page.id, pageWidgets)
    const { left, bottom, right, top } = box
    const normal = next++ + ' 0 R'
    let ap = normal
    if (buttons) {
      const on = next++ + ' 0 R'
      const name = kind === 'checkbox' ? 'Yes' : options[position]
      if (name === undefined) return invalid()
      write(normal, button(box, false))
      write(on, button(box, true))
      ap = `<< /Off ${normal} /${name} ${on} >>`
    } else write(normal, appearance({ ...box, framed: true }, ''))
    write(
      id,
      `<< /Type /Annot /Subtype /Widget /Parent ${owner} /P ${page.id} /F 4 /Rect [${left} ${bottom} ${right} ${top}] /BS << /W 1 >> /AP << /N ${ap} >>${buttons ? ' /AS /Off' : ''} >>`,
    )
  }
  if (next > 50001) return unsupported()
  const items = choice
    ? ' /Opt [' + options.map((s) => '(' + s.replaceAll(/[()\\]/g, '\\$&') + ')').join(' ') + ']'
    : ''
  const content = buttons ? '/Btn /V /Off' : (choice ? '/Ch' : '/Tx /V ()') + ` /DA (${font} 0 Tf 0 g)`
  write(owner, `<< /FT ${content} /T (${design.name}) /Ff ${flags}${items} /Kids [${children.join(' ')}] >>`)
  const refs = prior.fields.map((field) => field.fieldId.slice(2, -1).replace('g', ' ') + ' R')
  refs.splice(index, 0, owner)
  form.set('/Fields', packed(refs))
  const ref = reference(input)
  const catalog = new Map(root.fields)
  catalog.set('/AcroForm', group(form))
  const body = literal(group(ref === undefined ? catalog : form))
  if (body === undefined) return unsupported()
  write(ref ?? file.root, body)
  for (const [page, widgets] of annotations) {
    const leaf = file.resolve(page)
    if (isRefusal(leaf)) return leaf
    const data = new Map(leaf.fields)
    if (data.has('/Tabs') && data.get('/Tabs') !== '/A') return unsupported()
    const old = data.get('/Annots')
    if (old !== undefined && (typeof old !== 'object' || old.kind !== 'array')) return unsupported()
    const list = [...(old?.items ?? [])]
    const before = list.findIndex((item) => typeof item === 'string' && successors.has(item))
    list.splice(before < 0 ? list.length : before, 0, ...widgets)
    data.set('/Annots', packed(list))
    const serialized = literal(group(orderPage(data)))
    if (serialized === undefined) return unsupported()
    write(page, serialized)
  }
  return new Map([...entries].sort(([a], [b]) => a - b))
}
