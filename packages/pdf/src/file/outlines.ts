import { isRefusal, type Refusal } from '@office/core'
import { Bookmarks, type Bookmark } from '../model/outline.ts'
import { invalid, reference, unsupported, type Dictionary, type ObjectFile, type Value } from './objects.ts'
import type { Sheet } from './page-tree.ts'

export interface OutlineData { readonly entries: readonly Bookmark[]; readonly objects: ReadonlySet<string> }

function decode(value: Value | undefined): string | undefined {
  if (typeof value !== 'string') return undefined
  if (value.startsWith('(')) return value.slice(1, -1).replaceAll(/\\([()\\])/g, '$1')
  if (!/^<FEFF(?:[A-F0-9]{4})+>$/i.test(value)) return undefined
  let title = ''
  for (let i = 5; i < value.length - 1; i += 4) title += String.fromCharCode(Number.parseInt(value.slice(i, i + 4), 16))
  return title
}
export function readOutline(file: ObjectFile, pages: readonly Sheet[]): OutlineData | Refusal {
  const catalog = file.resolve(file.root)
  if (isRefusal(catalog)) return catalog
  const entries: Bookmark[] = [], objects = new Set<string>()
  if (!catalog.fields.has('/Outlines')) return { entries, objects }
  const root = reference(catalog.fields.get('/Outlines'))
  if (root === undefined) return unsupported()
  const tree = file.resolve(root)
  if (isRefusal(tree)) return tree
  if (tree.stream !== undefined || tree.fields.get('/Type') !== '/Outlines' || tree.fields.size !== 4) return unsupported()
  const targets = new Map(pages.map(({ id }, i) => [id, i + 1]))
  objects.add(root)
  const permitted = new Set(['/Parent', '/Title', '/Dest', '/Prev', '/Next', '/First', '/Last', '/Count'])
  function visit(parent: string, fields: Dictionary, depth: number): Refusal | undefined {
    const before = entries.length
    let current = reference(fields.get('/First')), previous: string | undefined
    if (current === undefined || depth > 15) return invalid()
    while (current !== undefined) {
      if (objects.has(current) || entries.length >= 512) return invalid()
      objects.add(current)
      const node = file.resolve(current)
      if (isRefusal(node)) return node
      const item = node.fields
      if (node.stream !== undefined || [...item.keys()].some((key) => !permitted.has(key))) return unsupported()
      if (item.get('/Parent') !== parent || item.get('/Prev') !== previous) return invalid()
      const title = decode(item.get('/Title')), dest = item.get('/Dest')
      if (title === undefined || typeof dest !== 'object' || dest.kind !== 'array' || dest.items.length !== 2 || dest.items[1] !== '/Fit') return unsupported()
      const page = targets.get(reference(dest.items[0]) ?? '')
      if (page === undefined) return invalid()
      entries.push({ title, page, depth })
      if (item.has('/First') || item.has('/Last') || item.has('/Count')) {
        const failed = visit(current, item, depth + 1)
        if (failed !== undefined) return failed
      }
      previous = current
      current = reference(item.get('/Next'))
      if (current === undefined && item.has('/Next')) return invalid()
    }
    return previous === fields.get('/Last') && entries.length - before === fields.get('/Count') ? undefined : invalid()
  }
  const failed = visit(root, tree.fields, 0)
  if (failed !== undefined) return failed
  const parsed = Bookmarks.safeParse(entries)
  return parsed.success ? { entries: parsed.data, objects } : invalid()
}

function encode(title: string): string {
  let hex = 'FEFF'
  for (let i = 0; i < title.length; i++) hex += title.charCodeAt(i).toString(16).padStart(4, '0')
  return '<' + hex.toUpperCase() + '>'
}
export function outlineObjects(entries: readonly Bookmark[], pages: readonly Sheet[], root: number): readonly string[] {
  if (entries.length === 0) return []
  const children = new Map<number, number[]>(), parents: number[] = [], ancestors = [root], counts = new Map<number, number>()
  for (const [i, item] of entries.entries()) {
    ancestors.length = item.depth + 1
    const id = root + i + 1, parent = ancestors[item.depth] ?? root
    parents.push(parent)
    const siblings = children.get(parent) ?? []
    siblings.push(id)
    children.set(parent, siblings)
    for (const key of ancestors) counts.set(key, (counts.get(key) ?? 0) + 1)
    ancestors.push(id)
  }
  function branch(id: number): string {
    const list = children.get(id)
    return list === undefined ? '' : ` /First ${list[0]} 0 R /Last ${list.at(-1)} 0 R /Count ${counts.get(id)}`
  }
  const result = [`<< /Type /Outlines${branch(root)} >>`]
  for (const [i, item] of entries.entries()) {
    const id = root + i + 1, parent = parents[i] ?? root, siblings = children.get(parent) ?? [], pos = siblings.indexOf(id)
    const prev = pos > 0 ? ` /Prev ${siblings[pos - 1]} 0 R` : '', next = pos + 1 < siblings.length ? ` /Next ${siblings[pos + 1]} 0 R` : ''
    result.push(`<< /Title ${encode(item.title)} /Parent ${parent} 0 R${prev}${next}${branch(id)} /Dest [${pages[item.page - 1]?.id} /Fit] >>`)
  }
  return result
}
