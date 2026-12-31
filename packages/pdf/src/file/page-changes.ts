import { Schema } from 'effect'
import { authorWidgets } from './widget-objects.ts'
import type { FormField } from '../model/form-field.ts'
import { fillEntries } from './fill-objects.ts'
import { physicalBoxes } from './physical-boxes.ts'
import type { ArrangementState, PageEntry } from '../model/page-arrangement.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { base64, fromBase64 } from '@office/draw'
import { invalid, stale, PagePatch, type PageChange, type Transition } from '../model/page-arrangement.ts'
import { literal } from './inserted-pages.ts'
import { writeObjects } from './save-pdf.ts'
import { reference, unsupported, type ObjectFile, type ObjectBody, type Value, type Dictionary } from './objects.ts'
import type { Sheet } from './page-tree.ts'

interface Updates {
  readonly get: (id: string) => Dictionary | undefined
  readonly set: (id: string, value: Dictionary) => void
}
function encoded(bytes: Uint8Array) {
  let text = ''
  const block = 3 * 8192
  for (let i = 0; i < bytes.length; i += block) text += base64(bytes.subarray(i, i + block))
  return text
}
const number = (id: string) => Number.parseInt(id, 10)
function replace(value: Value | undefined, removed: ReadonlySet<string>, target: string) {
  if (typeof value !== 'object' || value.kind !== 'array' || !removed.has(reference(value.items[0]) ?? ''))
    return undefined
  return { kind: 'array' as const, items: [target, ...value.items.slice(1)] }
}
function repair(file: ObjectFile, updates: Updates, removed: ReadonlySet<string>, target: string) {
  for (let i = 1; i <= file.count; i++) {
    if (file.free.has(i)) continue
    const ref = i + ' 0 R'
    const obj = file.resolve(ref)
    if (isRefusal(obj)) return obj
    const data = updates.get(ref) ?? obj.fields
    const dest = replace(data.get('/Dest'), removed, target)
    const names = data.get('/Dests')
    if (dest === undefined && names === undefined) continue
    if (obj.stream !== undefined) return unsupported()
    const changed = new Map(data)
    if (dest !== undefined) changed.set('/Dest', dest)
    if (names !== undefined) {
      if (typeof names !== 'object' || names.kind !== 'dictionary') return unsupported()
      changed.set('/Dests', {
        kind: 'dictionary',
        fields: new Map([...names.fields].map(([key, value]) => [key, replace(value, removed, target) ?? value])),
      })
    }
    updates.set(ref, changed)
  }
  return undefined
}
function reachable(file: ObjectFile, updates: ReadonlyMap<string, Dictionary>) {
  const seen = new Set([file.root])
  function visit(value: Value) {
    if (typeof value === 'object') {
      const items = value.kind === 'array' ? value.items : value.fields.values()
      for (const item of items) visit(item)
    } else {
      const id = reference(value)
      if (id !== undefined) seen.add(id)
    }
  }
  for (const id of seen) {
    const item = file.resolve(id)
    if (isRefusal(item)) return item
    for (const value of (updates.get(id) ?? item.fields).values()) visit(value)
  }
  return seen
}
export function reparent(file: ObjectFile, id: string, root: string) {
  const item = file.resolve(id)
  if (isRefusal(item)) return item
  if (item.stream !== undefined) return unsupported()
  const fields = new Map(item.fields)
  let parent = reference(fields.get('/Parent'))
  const seen = new Set([id])
  while (parent !== root) {
    if (parent === undefined || seen.has(parent) || seen.size > 64) return unsupported()
    seen.add(parent)
    const ancestor = file.resolve(parent)
    if (isRefusal(ancestor)) return ancestor
    if (ancestor.fields.get('/Type') !== '/Pages') return unsupported()
    for (const name of ['/MediaBox', '/CropBox', '/Rotate', '/Resources']) {
      const value = ancestor.fields.get(name)
      if (!fields.has(name) && value !== undefined) fields.set(name, value)
    }
    parent = reference(ancestor.fields.get('/Parent'))
  }
  if (seen.size > 1) {
    fields.set('/Parent', root)
    return fields
  }
  return undefined
}
function plan(file: ObjectFile, pages: readonly Sheet[], step: PageChange, updates: Updates): Refusal | undefined {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog) || catalog.fields.has('/AcroForm')) return unsupported()
  if (
    step.prior.length !== pages.length ||
    pages.some(({ id, angle }, i) => step.prior[i]?.id !== id || step.prior[i].angle !== angle)
  )
    return stale()
  const picked = new Set<string>(step.ids)
  if (picked.size !== step.ids.length) return invalid()
  const all = pages.map((p) => p.id)
  const known = new Map(pages.map((page) => [page.id, page.angle]))
  const destination = 'before' in step ? step.before : 'redirect' in step ? step.redirect : null
  if (destination !== null && picked.has(destination)) return invalid()
  if ([...picked].some((ref) => !known.has(ref)) || (destination !== null && !known.has(destination)))
    return refuse('deleted', 'Choose current page references')
  if ('media' in step) {
    for (const page of pages)
      if (picked.has(page.id)) {
        const fields = physicalBoxes(file, page, step)
        if (isRefusal(fields)) return fields
        if (fields !== undefined) updates.set(page.id, fields)
      }
    return undefined
  }
  if ('angle' in step) {
    for (const id of picked) {
      const leaf = file.resolve(id)
      if (isRefusal(leaf)) return leaf
      if (leaf.stream !== undefined) return unsupported()
      if (known.get(id) !== step.angle) updates.set(id, new Map(leaf.fields).set('/Rotate', step.angle))
    }
    return undefined
  }
  const ids = all.filter((id) => !picked.has(id))
  if ('before' in step) ids.splice(step.before === null ? ids.length : ids.indexOf(step.before), 0, ...step.ids)
  if (ids.length === 0) return invalid()
  if (ids.every((id, i) => id === all[i]) && ids.length === all.length) return undefined
  const root = reference(catalog.fields.get('/Pages'))
  if (root === undefined) return unsupported()
  const branch = file.resolve(root)
  if (isRefusal(branch)) return branch
  if (branch.stream !== undefined) return unsupported()
  const fields = new Map(branch.fields)
  fields.set('/Kids', { kind: 'array', items: ids })
  fields.set('/Count', ids.length)
  updates.set(root, fields)
  for (const id of ids) {
    const leaf = reparent(file, id, root)
    if (isRefusal(leaf)) return leaf
    if (leaf !== undefined) updates.set(id, leaf)
  }
  if ('redirect' in step && step.redirect !== null) return repair(file, updates, picked, step.redirect)
  return undefined
}
export function pageFields(fields: Dictionary) {
  if (!fields.has('/AOBox') && !fields.has('/AOImages')) return fields
  const ordered = new Map(fields)
  for (const name of ['/AOBox', '/AOWrap', '/AOImages', '/Resources', '/Contents']) {
    const value = ordered.get(name)
    if (value !== undefined) {
      ordered.delete(name)
      ordered.set(name, value)
    }
  }
  return ordered
}
function altered(file: ObjectFile, pages: readonly Sheet[], bodies: readonly ObjectBody[], step: PageChange) {
  const updates = new Map<string, Dictionary>()
  const error = plan(file, pages, step, updates)
  if (error !== undefined) return error
  const entries = new Map<number, Uint8Array | null>()
  if (!('angle' in step) && !('media' in step)) {
    const before = reachable(file, new Map()),
      after = reachable(file, updates)
    if (isRefusal(before)) return before
    if (isRefusal(after)) return after
    if ('redirect' in step && step.ids.some((id) => after.has(id)))
      return refuse('invalid', 'Review incoming page references and choose a surviving destination')
    for (const id of before) if (!after.has(id)) entries.set(number(id), null)
  }
  let remaining = 16 * 1024 * 1024
  for (const [id, fields] of updates) {
    const n = number(id)
    if (entries.has(n)) continue
    const content = literal({ kind: 'dictionary', fields: pageFields(fields) })
    if (content === undefined) return unsupported()
    const body = id.slice(0, -1) + 'obj\n' + content + '\nendobj'
    remaining -= body.length
    if (remaining < 0) return unsupported()
    entries.set(
      n,
      Uint8Array.from(body, (c) => c.charCodeAt(0)),
    )
  }
  return patchOf(bodies, entries)
}
function patchOf(bodies: readonly ObjectBody[], entries: ReadonlyMap<number, Uint8Array | null> | Refusal) {
  if (isRefusal(entries)) return entries
  const parts = []
  for (const [n, body] of entries) {
    const old = bodies[n - 1]
    if (old === undefined && body !== null) {
      parts.push({ number: n, from: null, to: encoded(body) })
      continue
    }
    if (!(old instanceof Uint8Array)) return unsupported()
    parts.push({ number: n, from: encoded(old), to: body === null ? null : encoded(body) })
  }
  return Schema.decodeUnknownSync(PagePatch)({ parts })
}
export function arrange(file: ObjectFile, pages: readonly Sheet[], bodies: readonly ObjectBody[], step: Transition) {
  if ('edits' in step) return unsupported()
  const patch =
    'parts' in step
      ? step
      : 'fieldId' in step
        ? patchOf(bodies, fillEntries(file, pages, step))
        : 'widgets' in step
          ? patchOf(bodies, authorWidgets(file, pages, step, pageFields))
          : altered(file, pages, bodies, step)
  if (isRefusal(patch)) return patch
  const changed = [...bodies]
  for (const { number: n, from, to } of patch.parts) {
    const item = changed[n - 1]
    if (
      (item === undefined &&
        ((!('fieldId' in step) && !('widgets' in step)) || n !== changed.length + 1 || to === null)) ||
      (item instanceof Uint8Array ? encoded(item) : null) !== from
    )
      return stale()
    changed[n - 1] = to === null ? { generation: 1 } : fromBase64(to)
  }
  const bytes = patch.parts.length === 0 ? file.bytes : writeObjects(file, changed)
  if (isRefusal(bytes)) return bytes
  return {
    bytes,
    inverse: Schema.decodeUnknownSync(PagePatch)({
      parts: patch.parts.map(({ number, from, to }) => ({ number, from: to, to: from })),
    }),
  }
}

interface OpenPages {
  readonly reader: {
    readonly fields: () => readonly FormField[]
    readonly pageIndex: () => readonly PageEntry[] | Refusal
  }
  readonly rearrange: (step: Transition) => ReturnType<typeof arrange>
}
export function arrangementOf<T extends OpenPages>(
  source: () => T,
  open: (bytes: Uint8Array) => T | Refusal,
  apply: (next: T) => void,
): NonNullable<ArrangementState['arrangement']> {
  let cached:
    { readonly source: T; readonly step: Transition; readonly inverse: PagePatch; readonly next: T } | undefined
  function prepare(step: Transition) {
    const file = source()
    if (cached?.source === file && cached.step === step) return cached
    const result = file.rearrange(step)
    if (isRefusal(result)) return result
    const next = open(result.bytes)
    if (isRefusal(next)) return next
    cached = { source: file, step, inverse: result.inverse, next }
    return cached
  }
  return {
    fields: () => source().reader.fields(),
    pages: () => source().reader.pageIndex(),
    check: (step) => {
      const value = prepare(step)
      return isRefusal(value) ? value : undefined
    },
    apply: (step) => {
      const value = prepare(step)
      if (isRefusal(value)) throw Error('Missing checked PDF page change')
      apply(value.next)
      cached = undefined
      return value.inverse
    },
  }
}
