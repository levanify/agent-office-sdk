import { isRefusal, refuse } from '@office/core'
import {
  child,
  elementsOf,
  everyElement,
  mapElements,
  textOf,
  withAttributes,
  withChildren,
  type Element,
  type Node,
  type Relation,
} from '@office/ooxml'
import type { Making } from './making.ts'
import { relationTypes } from './parts.ts'
import { ownMark } from './steps.ts'
import { seated } from './story.ts'
import { fresh, type Invalid } from './targets.ts'
import { setting, valueOf, withoutIds } from './tree.ts'

const leftOut: ReadonlySet<string> = new Set([
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:commentReference',
  'w:proofErr',
  'w:lastRenderedPageBreak',
  'w:permStart',
  'w:permEnd',
])
const reasons: readonly (readonly [string, RegExp])[] = [
  ['a footnote', /^w:(foot|end)noteReference$/],
  ['a tracked change', /^w:(ins|del|move(From|To).*|cell(Ins|Del|Merge)|.*Change)$/],
  ['a section break', /^w:sectPr$/],
  ['a chart or diagram', /^(c|cx):chart$|^dgm:relIds$/],
  ['an embedded object', /^w:(object|altChunk|control)$/],
]
const controls: readonly (readonly [string, RegExp])[] = [
  ['a linked number', /^office:/],
  ['a citation', /^ao-(cite|source|references|publication)/],
  ['a subject mark', /^ao-index-/],
]
const instructed = (e: Element): string | undefined =>
  e.name === 'w:fldSimple' ? e.attributes['w:instr'] : e.name === 'w:instrText' ? textOf(e) : undefined

function heldBy(e: Element): string | undefined {
  if (e.name === 'w:sdt') {
    const tag = valueOf(child(e, 'w:sdtPr'), 'w:tag') ?? ''
    return controls.find(([, form]) => form.test(tag))?.[0]
  }
  if (/^\s*TOC\b/i.test(instructed(e) ?? '')) return 'a table of contents'
  return reasons.find(([, form]) => form.test(e.name))?.[0]
}
const without = (e: Element, gone: (c: Element) => boolean): Element =>
  withChildren(
    e,
    e.children.flatMap((c): readonly Node[] => (typeof c === 'string' ? [c] : gone(c) ? [] : [without(c, gone)])),
  )
function related(
  blocks: readonly Element[],
  relationOf: (id: string) => Relation | undefined,
  relate: (r: Relation) => string,
): readonly Element[] | Invalid {
  const ids = new Map<string, string>()
  for (const e of blocks.flatMap((b) => [...everyElement(b)]))
    for (const [name, id] of Object.entries(e.attributes)) {
      if (!name.startsWith('r:') || ids.has(id)) continue
      const relation = relationOf(id)
      if (relation === undefined || !(relation.type === relationTypes.image || relation.external))
        return refuse('invalid', 'A fragment cannot hold an embedded object. Leave it out')
      ids.set(id, relate(relation))
    }
  return blocks.map((b) =>
    mapElements(b, (e) => {
      const held = Object.entries(e.attributes).filter(([name]) => name.startsWith('r:'))
      return held.length === 0
        ? e
        : withAttributes(e, Object.fromEntries(held.map(([name, id]) => [name, ids.get(id)])))
    }),
  )
}
export function kept(
  making: Making,
  library: string,
  blocks: readonly Element[],
  what = 'A fragment',
): readonly Element[] | Invalid {
  const all = blocks.flatMap((b) => [...everyElement(b)])
  for (const e of all) {
    const held = heldBy(e)
    if (held !== undefined) return refuse('invalid', `${what} cannot hold ${held}. Choose other blocks`)
  }
  const idsOf = (name: string) => new Set(all.flatMap((e) => (e.name === name ? (e.attributes['w:id'] ?? []) : []))),
    starts = idsOf('w:bookmarkStart'),
    ends = idsOf('w:bookmarkEnd'),
    own = new Set(
      all.flatMap((e) => (e.attributes['w:name']?.startsWith(ownMark) === true ? (e.attributes['w:id'] ?? []) : [])),
    )
  const gone = (e: Element): boolean => {
    const id = e.attributes['w:id'] ?? ''
    return (
      leftOut.has(e.name) ||
      (/^w:bookmark(Start|End)$/.test(e.name) && (!starts.has(id) || !ends.has(id) || own.has(id)))
    )
  }
  return related(
    blocks.map((b) => without(withoutIds(b), gone)),
    (id) => making.doc.relation(making.doc.main, id),
    (r) => making.relate(r.type, r.target, r.external, library),
  )
}
export function copied(making: Making, library: string, blocks: readonly Element[]): readonly Element[] | Invalid {
  const names = new Map<string, string>(),
    numbers = new Map<string, string>(),
    lists = new Map<string, string>()
  const numbered = (id: string | undefined): string => {
    const known = numbers.get(id ?? '')
    if (known !== undefined) return known
    const made = making.number()
    numbers.set(id ?? '', made)
    return made
  }
  const listFor = (id: string): string => {
    const known = lists.get(id),
      level = making.doc.formatting.numbering.list(id)?.levels[0]
    if (known !== undefined || level === undefined || level.format === 'bullet') return known ?? id
    const made = making.restarted(id, 0, level.start)
    lists.set(id, made)
    return made
  }
  for (const e of blocks.flatMap((b) => [...everyElement(b)])) {
    const name = e.name === 'w:bookmarkStart' ? e.attributes['w:name'] : undefined
    if (name !== undefined) names.set(name, `${name.slice(0, 15)}_${fresh(making.context).slice(-24)}`)
  }
  const pointers = /(\b(?:REF|PAGEREF|NOTEREF)\s+"?|\\l\s+"?)([^\s"\\]+)/gi
  const pointed = (code: string): string =>
    code.replaceAll(pointers, (said, before: string, name: string) => {
      const next = names.get(name)
      return next === undefined ? said : before + next
    })
  const ready = related(
    blocks,
    (id) => making.doc.relation(library, id),
    (r) => making.relate(r.type, r.target, r.external),
  )
  if (isRefusal(ready)) return ready
  return ready.map((b) =>
    seated(
      mapElements(b, (e) => {
        const name = e.attributes['w:name'],
          anchor = e.attributes['w:anchor'],
          value = e.attributes['w:val'] ?? ''
        if (e.name === 'w:bookmarkStart')
          return withAttributes(e, { 'w:id': numbered(e.attributes['w:id']), 'w:name': names.get(name ?? '') })
        if (e.name === 'w:bookmarkEnd') return withAttributes(e, { 'w:id': numbered(e.attributes['w:id']) })
        if (e.name === 'w:hyperlink' && anchor !== undefined)
          return withAttributes(e, { 'w:anchor': names.get(anchor) ?? anchor })
        if (e.name === 'w:fldSimple') return withAttributes(e, { 'w:instr': pointed(e.attributes['w:instr'] ?? '') })
        if (e.name === 'w:instrText') return withChildren(e, [pointed(textOf(e))])
        if (e.name === 'w:sdtPr' && child(e, 'w:id') !== undefined)
          return withChildren(
            e,
            elementsOf(e).map((c) => (c.name === 'w:id' ? setting('w:id', making.number()) : c)),
          )
        if (e.name === 'wp:docPr' || e.name === 'pic:cNvPr') return withAttributes(e, { id: making.number() })
        return e.name === 'w:numId' ? withAttributes(e, { 'w:val': listFor(value) }) : e
      }),
      making.block,
    ),
  )
}
