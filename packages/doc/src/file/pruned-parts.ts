import { everyElement, textOfBytes, type Relation } from '@office/ooxml'
import type { Part } from '../model/parts.ts'

const named: ReadonlySet<string> = new Set([
  'image',
  'hyperlink',
  'chart',
  'chartEx',
  'header',
  'footer',
  'oleObject',
  'package',
  'diagramData',
  'diagramLayout',
  'diagramQuickStyle',
  'diagramColors',
  'aFChunk',
  'video',
  'audio',
  'media',
  'control',
])
const kindOf = (r: Relation): string => r.type.slice(r.type.lastIndexOf('/') + 1)

function usedIn(part: Part): (id: string) => boolean {
  if (part.content.kind === 'bytes') {
    const text = textOfBytes(part.content.bytes)
    return (id) => text.includes(`"${id}"`)
  }
  const used = new Set<string>()
  for (const e of everyElement(part.content.tree))
    for (const [name, value] of Object.entries(e.attributes))
      if (name.startsWith('r:') || name === 'o:relid') used.add(value)
  return (id) => used.has(id)
}
export function reached(parts: ReadonlyMap<string, Part>): ReadonlySet<string> {
  const seen = new Set<string>([''])
  for (const path of seen)
    for (const r of parts.get(path)?.relations ?? []) if (!r.external && parts.has(r.target)) seen.add(r.target)
  return seen
}
export function pruned(
  parts: ReadonlyMap<string, Part>,
  changed: ReadonlySet<string>,
  before = reached(parts),
): ReadonlyMap<string, Part> {
  const next = new Map(
    [...parts].map(([path, part]): readonly [string, Part] => {
      if (!changed.has(path) || path === '' || part.relations.length === 0) return [path, part]
      const used = usedIn(part),
        relations = part.relations.filter((r) => !named.has(kindOf(r)) || used(r.id))
      return [path, relations.length === part.relations.length ? part : { ...part, relations }]
    }),
  )
  const after = reached(next)
  for (const path of before) if (!after.has(path)) next.delete(path)
  return next
}
export interface Joined {
  readonly parts: ReadonlyMap<string, Part>
  readonly missing: ReadonlySet<string>
}
export function joined(parts: ReadonlyMap<string, Part>): Joined {
  const missing = new Set<string>()
  const next = new Map(
    [...parts].map(([path, part]): readonly [string, Part] => {
      const loose = part.relations.filter((r) => !r.external && !parts.has(r.target))
      if (loose.length === 0) return [path, part]
      const used = usedIn(part),
        gone = new Set(loose.filter((r) => !used(r.id)))
      for (const r of loose) if (!gone.has(r)) missing.add(r.target)
      return [path, gone.size === 0 ? part : { ...part, relations: part.relations.filter((r) => !gone.has(r)) }]
    }),
  )
  return { parts: next, missing }
}
