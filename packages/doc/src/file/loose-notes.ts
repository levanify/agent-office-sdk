import { elementsOf, everyElement, readXml, textOfBytes, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { isSeparator } from '../model/what-is-drawn.ts'

const kinds = [['footnotes', 'w:footnoteReference'], ['endnotes', 'w:endnoteReference']] as const
const referred = (trees: Iterable<Element>, mark: string): ReadonlySet<string> => { const out = new Set<string>(); for (const tree of trees) for (const e of everyElement(tree)) if (e.name === mark) out.add(e.attributes['w:id'] ?? ''); return out }

export function withoutLooseNotes(doc: DocReader, trees: ReadonlyMap<string, Element>, which: 'all' | 'new' = 'new'): ReadonlyMap<string, Element> {
  const out = new Map(trees)
  for (const [kind, mark] of kinds) {
    const path = doc.related(kind), notes = path === undefined ? undefined : trees.get(path)
    if (path === undefined || notes === undefined) continue
    const used = referred([...trees].filter(([p]) => p !== path).map(([, tree]) => tree), mark), loose = new Set(elementsOf(notes).filter((n) => !isSeparator(n) && !used.has(n.attributes['w:id'] ?? '')))
    if (loose.size === 0) continue
    const first = doc.original(doc.main), before = first === undefined ? new Set<string>() : referred([readXml(textOfBytes(first))], mark)
    const gone = new Set([...loose].filter((n) => { const id = n.attributes['w:id'] ?? ''; return which === 'all' || before.has(id) || doc.original(path) === undefined || !/^-?\d+$/.test(id) }))
    if (gone.size > 0) out.set(path, withChildren(notes, notes.children.filter((c) => typeof c === 'string' || !gone.has(c))))
  }
  return out
}
