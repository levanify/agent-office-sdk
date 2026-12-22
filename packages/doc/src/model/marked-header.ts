import { isRefusal, refuse } from '@office/core'
import { element, elementsOf, everyElement, mapElements, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { Section } from './flow.ts'
import type { Making } from './making.ts'
import { pageShape, type PageShape } from './measures.ts'
import { newEdge } from './new-edge.ts'
import { declared } from './parts.ts'
import { edgePath, edgeRelation, evenPages, hasEdge, sectionStep, withEdge, type EdgePages } from './section-changes.ts'
import { putting, type Invalid } from './targets.ts'
import { idOf, switchOf, withId } from './tree.ts'
import { managedMark, watermarkLabel, watermarkRun, type Mark } from './watermark.ts'

const variants = (doc: DocReader, s: Section): readonly EdgePages[] => [
  'default',
  ...(switchOf(s.properties, 'w:titlePg') === true ? ['first' as const] : []),
  ...(evenPages(doc) ? ['even' as const] : []),
]
export function markTitle(doc: DocReader, s: Section) {
  const labels = new Set<string>()
  for (const type of variants(doc, s)) {
    const path = edgePath(doc, s, 'header', type)
    if (path === undefined) continue
    for (const paragraph of doc.story(path)?.blocks ?? []) {
      for (const run of elementsOf(paragraph)) {
        const label = watermarkLabel(run)
        if (label !== undefined) labels.add(label)
      }
    }
  }
  return labels.size === 0 ? '' : '. ' + [...labels].join(', ')
}

function copyHeader(making: Making, before: Element | undefined, shape: PageShape, mark: Mark): string | Invalid {
  const content = (before === undefined ? [] : elementsOf(before)).map((p) =>
    withChildren(
      p,
      p.children.filter((c) => typeof c === 'string' || !managedMark(c)),
    ),
  )
  for (const block of content) {
    if (block.name !== 'w:p') return refuse('invalid', 'Change the watermark in a paragraph header without tables')
    for (const e of everyElement(block)) {
      if (
        ['w:drawing', 'w:pict', 'w:object', 'w:bookmarkStart', 'w:bookmarkEnd', 'w:sdt', 'w:ins', 'w:del'].includes(
          e.name,
        ) ||
        Object.keys(e.attributes).some((key) => key.startsWith('r:'))
      )
        return refuse('invalid', 'This header contains other drawings, references or tracked content. Keep it intact')
    }
  }
  const inside = making.block()
  const path = making.part('header', () =>
    withId(
      element('w:hdr', {
        ...before?.attributes,
        ...declared('w', 'r', 'wp', 'pic', 'a', 'w14', 'mc'),
        'mc:Ignorable': [...new Set([...(before?.attributes['mc:Ignorable']?.split(/\s+/u) ?? []), 'w14'])].join(' '),
      }),
      inside,
    ),
  )
  const blocks = content.map((p) => mapElements(p, (e) => (idOf(e) === undefined ? e : withId(e, making.block()))))
  const first = blocks[0] ?? withId(element('w:p'), making.block())
  if (mark !== null) {
    const main = making.path
    making.enter(path)
    const run = watermarkRun(making, mark, shape)
    making.enter(main)
    if (isRefusal(run)) return run
    blocks[0] = withChildren(first, [...first.children, run])
  } else if (blocks.length === 0) blocks.push(first)
  making.later(putting({ inside, after: null }, blocks))
  return making.relationTo('header', path)
}
export function markHeaders(making: Making, one: Section | undefined, mark: Mark) {
  const doc = making.doc,
    changed = new Map<Section, Element>(),
    copies = new Map<string, string>()
  function assign(s: Section, type: EdgePages, relation: string) {
    changed.set(s, withEdge(changed.get(s) ?? s.properties, 'header', type, relation))
  }
  for (const s of one === undefined ? doc.sections : [one]) {
    const shape = pageShape(s.properties)
    for (const type of variants(doc, s)) {
      const path = edgePath(doc, s, 'header', type)
      const before = path === undefined ? undefined : doc.tree(path)
      if (path !== undefined && !before) return refuse('invalid', 'The header could not be read')
      if (mark === null && (before === undefined || !elementsOf(before).some((p) => elementsOf(p).some(managedMark))))
        continue
      const key = JSON.stringify([path, shape.width, shape.height])
      const relation = copies.get(key) ?? copyHeader(making, before, shape, mark)
      if (isRefusal(relation)) return relation
      copies.set(key, relation)
      assign(s, type, relation)
      const after = one === undefined ? undefined : doc.sections[one.number]
      if (after && !hasEdge(after.properties, 'header', type)) {
        const prior =
          edgeRelation(doc, s, 'header', type) ??
          newEdge(making, 'header', [{ paragraph: '' }], pageShape(after.properties))
        if (isRefusal(prior)) return prior
        assign(after, type, prior)
      }
    }
  }
  return making.steps([...changed].flatMap(([s, p]) => sectionStep(doc, making, s, () => p)))
}
