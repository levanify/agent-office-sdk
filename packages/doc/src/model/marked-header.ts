import { isRefusal, refuse } from '@office/core'
import {
  element,
  elementsOf,
  everyElement,
  mapElements,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { Section } from './flow.ts'
import type { Making } from './making.ts'
import { pageShape, type PageShape } from './measures.ts'
import { newEdge } from './new-edge.ts'
import { declared, relationTypes } from './parts.ts'
import { edgePath, edgeRelation, evenPages, hasEdge, sectionStep, withEdge, type EdgePages } from './section-changes.ts'
import { putting, type Invalid } from './targets.ts'
import { idOf, switchOf, withId } from './tree.ts'
import { markKind, watermarkLabel, watermarkRun, type Mark } from './watermark.ts'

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

function copyBlocks(making: Making, source: string | undefined, content: readonly Element[]): Element[] | Invalid {
  const copies = new Map<Element, Element>()
  let cells = 0
  for (const block of content) {
    if (block.name !== 'w:p' && block.name !== 'w:tbl')
      return refuse('invalid', 'The header contains a block that cannot be copied')
    for (const e of everyElement(block)) {
      if (e.name === 'w:tc') cells++
      if (e.name === 'w:drawing') {
        const nodes = [...everyElement(e)]
        const blips = nodes.filter((n) => n.name === 'a:blip')
        const image = blips[0]
        const link = source === undefined ? undefined : making.doc.relation(source, image?.attributes['r:embed'])
        if (
          !image ||
          blips.length !== 1 ||
          nodes.filter((n) => n.name === 'pic:pic').length !== 1 ||
          !link ||
          link.external ||
          link.type !== relationTypes.image
        )
          return refuse('invalid', 'The header drawing must be an embedded picture')
        const part = making.doc.part(link.target)
        if (part?.content.kind !== 'bytes' || !part.type.startsWith('image/'))
          return refuse('invalid', 'The header picture is missing or not an image')
        const number = making.number()
        for (const n of nodes)
          if (n.name === 'wp:docPr' || n.name === 'pic:cNvPr') copies.set(n, withAttributes(n, { id: number }))
        copies.set(image, withAttributes(image, { 'r:embed': making.relate(link.type, link.target, false) }))
      }
      if (
        [
          'w:pict',
          'w:object',
          'w:bookmarkStart',
          'w:bookmarkEnd',
          'w:sdt',
          'w:ins',
          'w:del',
          'w:moveFrom',
          'w:moveTo',
        ].includes(e.name) ||
        Object.keys(e.attributes).some(
          (key) => key.startsWith('r:') && !(key === 'r:embed' && e.name === 'a:blip' && copies.has(e)),
        )
      )
        return refuse('invalid', 'This header contains unsupported references or tracked content. Keep it intact')
    }
  }
  return (
    making.cells(cells) ??
    content.map((p) => mapElements(p, (e) => copies.get(e) ?? (idOf(e) === undefined ? e : withId(e, making.block()))))
  )
}
function copyHeader(
  making: Making,
  source: string | undefined,
  before: Element | undefined,
  shape: PageShape,
  mark: Mark,
): string | Invalid {
  const content = (before === undefined ? [] : elementsOf(before)).map((p) =>
    withChildren(
      p,
      p.children.filter((c) => typeof c === 'string' || markKind(c) !== 'watermark'),
    ),
  )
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
  const main = making.path
  making.enter(path)
  const blocks = copyBlocks(making, source, content)
  const run = isRefusal(blocks) || mark === null ? undefined : watermarkRun(making, mark, shape)
  making.enter(main)
  if (isRefusal(blocks)) return blocks
  if (isRefusal(run)) return run
  if (run !== undefined) {
    const index = blocks.findIndex((p) => p.name === 'w:p')
    const first = blocks[index] ?? withId(element('w:p'), making.block())
    blocks[index < 0 ? blocks.length : index] = withChildren(first, [...first.children, run])
  }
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
      const marks = before === undefined ? [] : elementsOf(before).flatMap((p) => elementsOf(p).map(markKind))
      if (marks.includes('mixed')) return refuse('invalid', 'Separate the watermark from the other content in its run')
      if (mark === null && !marks.includes('watermark')) continue
      const key = JSON.stringify([path, shape.width, shape.height])
      const relation = copies.get(key) ?? copyHeader(making, path, before, shape, mark)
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
