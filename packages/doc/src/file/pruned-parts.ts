import { everyElement, textOfBytes, type Relation } from '@office/ooxml'
import type { Part } from '../model/parts.ts'

const named: ReadonlySet<string> = new Set(['image', 'hyperlink', 'chart', 'chartEx', 'header', 'footer', 'oleObject', 'package', 'diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors', 'aFChunk', 'video', 'audio', 'media', 'control'])
const kindOf = (r: Relation): string => r.type.slice(r.type.lastIndexOf('/') + 1)

function usedIn(part: Part): (id: string) => boolean {
  if (part.content.kind === 'bytes') { const text = textOfBytes(part.content.bytes); return (id) => text.includes(`"${id}"`) }
  const used = new Set<string>()
  for (const e of everyElement(part.content.tree)) for (const [name, value] of Object.entries(e.attributes)) if (name.startsWith('r:') || name === 'o:relid') used.add(value)
  return (id) => used.has(id)
}
export function reached(parts: ReadonlyMap<string, Part>): ReadonlySet<string> {
  const seen = new Set<string>([''])
  for (const path of seen) for (const r of parts.get(path)?.relations ?? []) if (!r.external && parts.has(r.target)) seen.add(r.target)
  return seen
}
export function pruned(parts: ReadonlyMap<string, Part>, changed: ReadonlySet<string>): ReadonlyMap<string, Part> {
  const before = reached(parts)
  const next = new Map([...parts].map(([path, part]): readonly [string, Part] => {
    if (!changed.has(path) || path === '' || part.relations.length === 0) return [path, part]
    const used = usedIn(part), relations = part.relations.filter((r) => !named.has(kindOf(r)) || used(r.id))
    return [path, relations.length === part.relations.length ? part : { ...part, relations }]
  }))
  const after = reached(next)
  for (const path of before) if (!after.has(path)) next.delete(path)
  return next
}
