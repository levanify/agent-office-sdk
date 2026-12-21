import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'

export interface Heading { readonly block: BlockId; readonly text: string; readonly level: number; readonly parent: BlockId | undefined; readonly above: readonly string[]; readonly label: string }
export function headingsOf(doc: DocReader): readonly Heading[] {
  const out: Heading[] = [], open: Heading[] = []
  for (const b of doc.blocks) {
    if (b.kind !== 'paragraph') continue
    const level = doc.formatting.paragraph(b.element).outline
    if (level === undefined) continue
    const text = doc.inline(b.element).text.replaceAll(/[\s\uFFFC]+/g, ' ').trim()
    if (text === '') continue
    while ((open.at(-1)?.level ?? -1) >= level) open.pop()
    const heading = { block: b.id, text, level, parent: open.at(-1)?.block, above: open.map((h) => h.text), label: doc.label(b.id)?.text ?? '' }
    out.push(heading)
    open.push(heading)
  }
  return out
}
const reserved = /^(?:(?:paragraph|table|section|picture|chart|footnote)\s+\d|change\s|k_[a-z0-9]+(?:$|[/:]))|[,>]\s*(?:paragraph|table)\s+\d+$|\/\s*link\s+\d+$/i
function reservedPlace(path: string): boolean {
  if (reserved.test(path)) return true
  if (!path.endsWith('"') && !path.endsWith('”')) return false
  const opening = path.search(/["“]/)
  return opening >= 0 && opening < path.length - 2
}
export function headingPlaces(all: readonly Heading[]): ReadonlyMap<string, string> {
  const places = new Map<string, string>(), first = new Map<string, BlockId>()
  for (const { block, above, text } of all) {
    const parts = [...above, text], path = parts.join(' > ')
    if (path.length > 2_000 || parts.some((part) => part.includes('>')) || reservedPlace(path)) {
      places.set(block, block)
      continue
    }
    const key = path.toLowerCase(), earlier = first.get(key)
    if (earlier === undefined) first.set(key, block)
    else places.set(earlier, earlier)
    places.set(block, earlier === undefined ? path : block)
  }
  return places
}
