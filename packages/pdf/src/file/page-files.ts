import { taking, readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { readOutline } from './outlines.ts'
import { jobFields } from './job-fields.ts'
import { pageTree, type Sheet } from './page-tree.ts'
import { Resources } from './job-resources.ts'
import { full, Output } from './job-output.ts'
import { reparent, pageFields } from './page-changes.ts'
import {
  invalid,
  openObjects,
  reference,
  unsupported,
  type ObjectFile,
  type Value,
  type Dictionary,
} from './objects.ts'

const pages = Schema.Array(Schema.String.check(Schema.isPattern(/^[1-9][0-9]{0,4} 0 R$/))).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(512),
)
const file = taking({
  bytes: Schema.instanceOf(Uint8Array).annotate({ wanted: 'Uint8Array' }),
  pages: Schema.optional(pages),
})
export interface FileInput {
  readonly bytes: Uint8Array
  readonly pages?: readonly string[] | undefined
}
type Open = (input: Uint8Array) => { readonly count: number } | Refusal
const wrong = () => refuse('invalid', 'Choose distinct PDF pages from each source')
function incoming(catalog: Dictionary, selected: ReadonlyMap<string, string>, out: Output) {
  const names = new Map<string, string>()
  const dests = catalog.get('/Dests')
  if (dests === undefined) return names
  if (typeof dests !== 'object' || dests.kind !== 'dictionary') return unsupported()
  for (const [name, dest] of dests.fields) {
    if (typeof dest !== 'object' || dest.kind !== 'array') return unsupported()
    const target = selected.get(reference(dest.items[0]) ?? '')
    if (target === undefined) continue
    const mapped = '/' + out.anchors.take(name.slice(1))
    names.set(name, mapped)
    out.destinations.set(mapped, { kind: 'array', items: [target, '/Fit'] })
  }
  return names
}
function annotations(
  file: ObjectFile,
  page: Sheet,
  selected: ReadonlyMap<string, string>,
  names: ReadonlyMap<string, string>,
  fields: ReadonlyMap<string, string>,
  resources: Resources,
  out: Output,
) {
  const refs: string[] = []
  const items = page.annotations
  if (items === undefined) return refs
  if (typeof items !== 'object' || items.kind !== 'array') return unsupported()
  for (const value of items.items) {
    const ref = reference(value)
    if (ref === undefined) return unsupported()
    const item = file.resolve(ref)
    if (isRefusal(item)) return item
    const data = new Map(item.fields)
    const widget = fields.get(ref)
    const dest = data.get('/Dest')
    if (widget !== undefined) {
      data.set('/T', '(' + out.names.take(widget) + ')')
    } else if (typeof dest === 'string') {
      const mapped = names.get(dest)
      if (mapped === undefined) {
        out.omitLink()
        continue
      }
      data.set('/Dest', mapped)
    } else if (typeof dest === 'object' && dest.kind === 'array' && !selected.has(reference(dest.items[0]) ?? '')) {
      out.omitLink()
      continue
    }
    resources.annotation(ref, data)
    if (widget !== undefined) {
      const target = resources.id(ref)
      if (isRefusal(target)) return target
      out.addField(target)
    }
    refs.push(ref)
  }
  return refs
}
function include(input: FileInput, source: number, out: Output, open: Open) {
  const check = open(input.bytes)
  if (isRefusal(check)) return check
  const file = openObjects(input.bytes)
  if (isRefusal(file)) return file
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  if (
    file.trailer.size !== 2 ||
    [...catalog.fields.keys()].some((key) => !['/Type', '/Pages', '/Dests', '/Outlines', '/AcroForm'].includes(key))
  )
    return unsupported()
  const root = reference(catalog.fields.get('/Pages'))
  if (root === undefined) return invalid()
  const branch = file.resolve(root)
  if (isRefusal(branch)) return branch
  const tree = pageTree(file.root, file.resolve, new Map())
  if (isRefusal(tree)) return tree
  const widgets = jobFields(file, tree.pages, catalog.fields.get('/AcroForm'))
  if (isRefusal(widgets)) return widgets
  const outline = readOutline(file, tree.pages)
  if (isRefusal(outline)) return outline
  const byId = new Map(tree.pages.map((page) => [page.id, page]))
  const ids = input.pages ?? [...byId.keys()]
  if (ids.length + out.count > 512) return full()
  const selected = new Map<string, string>(),
    positions = new Map<string, number>()
  for (const page of ids) {
    if (selected.has(page)) return wrong()
    if (!byId.has(page)) return refuse('deleted', 'Choose a current PDF page')
    const id = out.reserve()
    selected.set(page, id)
    positions.set(page, out.addPage(id, source, page))
  }
  const ancestors: number[] = []
  for (const entry of outline.entries) {
    const index = positions.get(tree.pages[entry.page - 1]?.id ?? '')
    while ((ancestors.at(-1) ?? -1) >= entry.depth) ancestors.pop()
    if (index === undefined) continue
    out.addMark({ ...entry, page: index, depth: ancestors.length })
    ancestors.push(entry.depth)
  }
  const names = incoming(catalog.fields, selected, out)
  if (isRefusal(names)) return names
  const resources = new Resources(file, out, selected)
  for (const [old, id] of selected) {
    const page = byId.get(old)
    if (!page) return invalid()
    const obj = file.resolve(old)
    if (isRefusal(obj)) return obj
    const inherited = reparent(file, old, root)
    if (isRefusal(inherited)) return inherited
    const values = new Map(inherited ?? obj.fields)
    if (
      [...values.keys()].some(
        (key) =>
          ![
            '/Type',
            '/Parent',
            '/Rotate',
            '/MediaBox',
            '/CropBox',
            '/UserUnit',
            '/Resources',
            '/Contents',
            '/Annots',
            '/AOBox',
            '/AOWrap',
            '/AOImages',
          ].includes(key),
      )
    )
      return unsupported()
    values.delete('/Parent')
    for (const key of ['/MediaBox', '/CropBox', '/Rotate', '/Resources']) {
      const value = branch.fields.get(key)
      if (value !== undefined && !values.has(key)) values.set(key, value)
    }
    const refs = annotations(file, page, selected, names, widgets, resources, out)
    if (isRefusal(refs)) return refs
    if (refs.length === 0) values.delete('/Annots')
    else values.set('/Annots', { kind: 'array', items: refs })
    const issue = resources.pictures(values)
    if (issue !== undefined) return issue
    const mapped = resources.dictionary(values, values.has('/AOImages'))
    if (isRefusal(mapped)) return mapped
    const fields = new Map<string, Value>([['/Type', '/Page'], ['/Parent', '2 0 R'], ...mapped])
    const result = out.write(id, pageFields(fields))
    if (result !== undefined) return result
  }
  return resources.flush()
}
function assemble(inputs: readonly FileInput[], open: Open) {
  const out = new Output()
  for (const [index, input] of inputs.entries()) {
    const error = include(input, index, out, open)
    if (error !== undefined) return error
  }
  const result = out.finish()
  if (isRefusal(result)) return result
  const checked = open(result.bytes)
  if (isRefusal(checked)) return checked
  return checked.count === result.lineage.length ? result : invalid()
}
export function combine(open: Open, inputs: readonly FileInput[]) {
  const parsed = readAs(Schema.Array(file).check(Schema.isMinLength(2), Schema.isMaxLength(8)), inputs)
  if (Result.isFailure(parsed)) return wrong()
  if (parsed.success.reduce((n, input) => n + input.bytes.length, 0) > 16 * 1024 * 1024) return full()
  return assemble(parsed.success, open)
}
export function split(open: Open, bytes: Uint8Array, partitions: readonly (readonly string[])[]) {
  if (bytes instanceof Uint8Array && bytes.length > 16 * 1024 * 1024) return full()
  const parsed = readAs(Schema.Array(pages).check(Schema.isMinLength(1), Schema.isMaxLength(16)), partitions)
  if (Result.isFailure(parsed) || !(bytes instanceof Uint8Array)) return wrong()
  const selected = parsed.success.flat()
  if (selected.length > 512 || new Set(selected).size !== selected.length) return wrong()
  const outputs = []
  let total = 0
  for (const group of parsed.success) {
    const result = assemble([{ bytes, pages: group }], open)
    if (isRefusal(result)) return result
    total += result.bytes.length
    if (total > 32 * 1024 * 1024) return full()
    outputs.push(result)
  }
  return outputs
}
