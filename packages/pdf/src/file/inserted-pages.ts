import type { RunId } from '../model/imported-run.ts'
import type { Run } from './imported-runs.ts'
import { isRefusal } from '@office/core'
import { pageId } from '../model/outline.ts'
import type { PageOrder, PageUpdate } from '../model/page-insertion.ts'
import { latin, reference, unsupported, type ObjectFile, type ObjectBody, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'

const object = (ref: string, body: string) => ref.slice(0, -1) + 'obj\n' + body + '\nendobj'
const pageReference = (id: PageUpdate['id']) => id.slice(2, -1).replace('g', ' ') + ' R'
export function literal(value: Value): string | undefined {
  if (typeof value === 'string') return value
  if (typeof value === 'number') return String(value).includes('e') ? undefined : String(value)
  if (value.kind === 'array') {
    const items = value.items.map(literal)
    return items.includes(undefined) ? undefined : '[' + items.join(' ') + ']'
  }
  const tokens: string[] = []
  for (const [key, item] of value.fields) {
    const text = literal(item)
    if (text === undefined) return undefined
    tokens.push(key, text)
  }
  return tokens.length === 0 ? '<< >>' : '<< ' + tokens.join(' ') + ' >>'
}

export function insertedPages(
  file: ObjectFile,
  pages: readonly Sheet[],
  original: readonly ObjectBody[],
  changes: readonly PageUpdate[],
  reserved = 0,
) {
  if (changes.length === 0 && original.length >= reserved) return { bodies: original, ordered: pages }
  const bodies = [...original],
    ordered = [...pages],
    branches = new Map<string, Map<string, Value>>(),
    parents = new Map<string, string>()
  if (reserved >= 50000) return unsupported()
  while (bodies.length < reserved) bodies.push({ generation: 1 })
  if (changes.length === 0) return { bodies, ordered }
  while (bodies.length < file.count) bodies.push({ generation: 1 })
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const root = reference(catalog.fields.get('/Pages'))
  if (root === undefined) return unsupported()
  for (const change of changes) {
    const { after, width, height, rotation, append } = change
    const index = after === null ? 0 : ordered.findIndex((page) => page.id === pageReference(after)) + 1
    if (after !== null && index === 0) return unsupported()
    const ref = pageReference(change.id)
    const anchor = ordered[after === null ? 0 : index - 1]
    if (anchor === undefined) return unsupported()
    const child = append ? anchor.id : ref
    let parent = parents.get(child)
    if (parent === undefined) {
      const leaf = file.resolve(child)
      if (isRefusal(leaf)) return leaf
      parent = reference(leaf.fields.get('/Parent'))
    }
    if (parent === undefined) return unsupported()
    const box = '[0 0 ' + width + ' ' + height + ']'
    const raw = object(
      ref,
      '<< /Type /Page /Parent ' +
        parent +
        ' /MediaBox ' +
        box +
        ' /CropBox ' +
        box +
        ' /Rotate ' +
        rotation +
        ' /Resources << >> >>',
    )
    const slot = Number.parseInt(ref, 10) - 1
    if (ref !== String(slot + 1) + ' 0 R') return unsupported()
    const stored = bodies[slot]
    if (append) {
      if (
        slot === bodies.length
          ? bodies.length >= 49998
          : stored === undefined || stored instanceof Uint8Array || stored.generation !== 1
      )
        return unsupported()
      parents.set(ref, parent)
      bodies[slot] = Uint8Array.from(raw, (c) => c.charCodeAt(0))
      ordered.splice(index, 0, {
        id: ref,
        media: { left: 0, bottom: 0, right: width, top: height },
        groups: anchor.groups,
        annotations: undefined,
        contents: undefined,
        resources: undefined,
        unit: 1,
        left: 0,
        bottom: 0,
        right: width,
        top: height,
        angle: rotation,
      })
    } else {
      if (ordered[index]?.id !== ref || !(stored instanceof Uint8Array) || latin(stored) !== raw) return unsupported()
      if (slot === bodies.length - 1) bodies.pop()
      else bodies[slot] = { generation: 1 }
      ordered.splice(index, 1)
    }
    let below = child
    const seen = new Set<string>()
    for (;;) {
      if (seen.has(parent)) return unsupported()
      seen.add(parent)
      let fields = branches.get(parent)
      if (fields === undefined) {
        const node = file.resolve(parent)
        if (isRefusal(node) || node.stream !== undefined || node.fields.get('/Type') !== '/Pages') return unsupported()
        fields = new Map(node.fields)
        branches.set(parent, fields)
      }
      const list = fields.get('/Kids'),
        count = fields.get('/Count')
      if (typeof list !== 'object' || list.kind !== 'array' || typeof count !== 'number') return unsupported()
      const position = list.items.indexOf(below)
      if (position < 0) return unsupported()
      if (below === child) {
        const items = [...list.items]
        if (append) items.splice(position + (after === null ? 0 : 1), 0, ref)
        else items.splice(position, 1)
        fields.set('/Kids', { kind: 'array', items })
      }
      fields.set('/Count', count + (append ? 1 : -1))
      if (parent === root) break
      below = parent
      parent = reference(fields.get('/Parent'))
      if (parent === undefined) return unsupported()
    }
  }
  for (const [ref, fields] of branches) {
    const body = literal({ kind: 'dictionary', fields })
    if (body === undefined) return unsupported()
    bodies[Number.parseInt(ref, 10) - 1] = Uint8Array.from(object(ref, body), (c) => c.charCodeAt(0))
  }
  return { bodies, ordered }
}

export interface PlannedPages extends PageOrder {
  readonly changes: readonly PageUpdate[]
  readonly fork: () => PlannedPages
}
export function plannedPages(
  file: ObjectFile,
  pages: readonly Sheet[],
  bodies: readonly ObjectBody[],
  available: number,
  reserved: () => number,
  initial: readonly PageUpdate[] = [],
): PlannedPages {
  const changes = [...initial]
  let targets = pages.map((page) => pageId(page.id))
  const alter = ({ id, after, append }: PageUpdate) => {
    const at = after === null ? 0 : targets.indexOf(after) + 1
    targets = append ? [...targets.slice(0, at), id, ...targets.slice(at)] : targets.filter((t) => t !== id)
  }
  initial.forEach(alter)
  return {
    changes,
    get targets() {
      return targets
    },
    get next() {
      const last = changes.at(-1)
      const end = last === undefined ? file.count : Number.parseInt(pageReference(last.id), 10)
      return pageId(String(Math.max(end, reserved()) + 1) + ' 0 R')
    },
    supports: (change) =>
      change.append
        ? changes.length < available && !isRefusal(insertedPages(file, pages, bodies, [...changes, change], reserved()))
        : changes.at(-1)?.id === change.id,
    apply: (change) => {
      if (change.append) changes.push(change)
      else changes.pop()
      alter(change)
    },
    fork: () => plannedPages(file, pages, bodies, available, reserved, changes),
  }
}

export function numberedRuns(runs: ReadonlyMap<RunId, Run>, targets: PageOrder['targets'], order: PlannedPages) {
  if (order.changes.length === 0) return runs
  const numbers = new Map(order.targets.map((id, i) => [id, i + 1]))
  return new Map(
    [...runs].map(([id, run]) => {
      const source = targets[run.page - 1]
      const page = source === undefined ? undefined : numbers.get(source)
      if (page === undefined) throw Error('Missing imported text page')
      return [id, { ...run, page }]
    }),
  )
}
