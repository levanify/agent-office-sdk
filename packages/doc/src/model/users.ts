import { elementsOf, everyElement, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { relationTypes } from './parts.ts'

type Counts = ReadonlyMap<string, number>
const named: ReadonlyMap<string, string> = new Map([
  ['w:pStyle', 'w:style'],
  ['w:rStyle', 'w:style'],
  ['w:tblStyle', 'w:style'],
  ['w:basedOn', 'w:style'],
  ['w:next', 'w:style'],
  ['w:link', 'w:style'],
  ['w:styleLink', 'w:style'],
  ['w:numStyleLink', 'w:style'],
  ['w:numId', 'w:num'],
  ['w:abstractNumId', 'w:abstractNum'],
])
const gathered: ReadonlySet<string> = new Set([
  relationTypes.styles,
  relationTypes.numbering,
  relationTypes.settings,
  relationTypes.footnotes,
  relationTypes.endnotes,
  relationTypes.glossary,
])
export const gathers = (type: string): boolean => gathered.has(type)
export function namesIn(elements: readonly Element[]): Counts {
  const counts = new Map<string, number>(),
    one = (key: string): void => {
      counts.set(key, (counts.get(key) ?? 0) + 1)
    }
  for (const top of elements)
    for (const e of everyElement(top)) {
      const kind = named.get(e.name)
      if (kind !== undefined) one(`${kind}/${e.attributes['w:val'] ?? ''}`)
      if ((e.name === 'w:headerReference' || e.name === 'w:footerReference') && e.attributes['w:type'] === 'even')
        one('w:evenAndOddHeaders')
      for (const name in e.attributes) if (name.startsWith('r:')) one(`r ${e.attributes[name] ?? ''}`)
    }
  return counts
}

export class Users {
  readonly #known = new WeakMap<object, Counts>()
  #names(doc: DocReader, path: string): Counts {
    const story = doc.story(path),
      tree = story === undefined ? doc.tree(path) : undefined,
      key = story?.nodes ?? tree
    if (key === undefined) return new Map()
    const known = this.#known.get(key) ?? namesIn(story?.blocks ?? (tree === undefined ? [] : [tree]))
    this.#known.set(key, known)
    return known
  }
  readonly ofPart = (doc: DocReader, path: string): number =>
    doc.paths.reduce(
      (sum, from) => sum + (doc.part(from)?.relations.filter((r) => !r.external && r.target === path).length ?? 0),
      0,
    )
  readonly ofRelation = (doc: DocReader, path: string, id: string): number => {
    const relation = doc.relation(path, id),
      tree = relation !== undefined && gathered.has(relation.type) ? doc.tree(relation.target) : undefined
    return tree === undefined
      ? (this.#names(doc, path).get(`r ${id}`) ?? 0)
      : elementsOf(tree).filter((e) => e.name === 'w:style' || e.attributes['w:type'] === undefined).length
  }
  readonly ofSlot = (doc: DocReader, key: string): number =>
    doc.paths.reduce((sum, path) => sum + (this.#names(doc, path).get(key) ?? 0), 0)
}
