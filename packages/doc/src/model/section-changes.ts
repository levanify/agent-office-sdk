import { isRefusal, refuse } from '@office/core'
import { child, childrenOf, element, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { Section } from './flow.ts'
import { readBlockId, type BlockId } from './ids.ts'
import type { Making } from './making.ts'
import type { Step } from './steps.ts'
import { found, instead, putting, type Invalid } from './targets.ts'
import { idOf, put, wholeOf, withId, withProperties } from './tree.ts'
import { sectionOf } from './measures.ts'

export function sectionAt(doc: DocReader, address: string | undefined): Section | Invalid {
  const last = doc.sections.at(-1)
  if (address === undefined) return last ?? refuse('invalid', 'This document has no section')
  const at = found(doc, address)
  if (isRefusal(at)) return at
  const own = /^section\s/i.test(address.trim())
    ? doc.sections.find((s) => s.id === at.id)
    : doc.sections.find((s) => s.id === at.id && at.element.name === 'w:sectPr')
  return (
    own ??
    (doc.blockAt(at.id) === undefined ? undefined : sectionOf(doc, at.id)) ??
    refuse('invalid', `${address} is not a section. This document has ${doc.sections.length}`)
  )
}
export function sectionStep(
  doc: DocReader,
  making: Making,
  section: Section,
  change: (properties: Element) => Element,
): readonly Step[] {
  const holder = doc.find(section.id)
  if (holder === undefined) return []
  if (holder.name === 'w:sectPr') {
    const step = instead(doc, withId(change(holder), section.id))
    return step === undefined ? [] : [step]
  }
  if (holder.name === 'w:p') {
    const step = instead(
      doc,
      withProperties(holder, 'w:pPr', (s) => put(s, change(child(s, 'w:sectPr') ?? element('w:sectPr')))),
    )
    return step === undefined ? [] : [step]
  }
  const last = doc.body.blocks.at(-1)
  return [
    putting({ inside: doc.body.id, after: last === undefined ? null : (idOf(last) ?? null) }, [
      withId(change(element('w:sectPr')), making.block()),
    ]),
  ]
}
export const edgeKinds = ['header', 'footer'] as const
export type EdgeKind = (typeof edgeKinds)[number]
export type EdgePages = 'default' | 'first' | 'even'
const referenceName = (kind: EdgeKind): string => (kind === 'header' ? 'w:headerReference' : 'w:footerReference')
export const hasEdge = (properties: Element | undefined, kind: EdgeKind, pages: EdgePages): boolean =>
  childrenOf(properties, referenceName(kind)).some((e) => (e.attributes['w:type'] ?? 'default') === pages)
export function edgeRelation(doc: DocReader, section: Section, kind: EdgeKind, pages: EdgePages): string | undefined {
  for (let at = section.number - 1; at >= 0; at--) {
    const id = childrenOf(doc.sections[at]?.properties, referenceName(kind)).find(
      (e) => (e.attributes['w:type'] ?? 'default') === pages,
    )?.attributes['r:id']
    if (id !== undefined) return id
  }
  return undefined
}
export const edgePath = (doc: DocReader, section: Section, kind: EdgeKind, pages: EdgePages): string | undefined =>
  doc.relation(doc.main, edgeRelation(doc, section, kind, pages))?.target
export function withEdge(properties: Element, kind: EdgeKind, pages: EdgePages, relation: string | undefined): Element {
  const name = referenceName(kind),
    kept = properties.children.filter(
      (c) => typeof c === 'string' || c.name !== name || (c.attributes['w:type'] ?? 'default') !== pages,
    )
  if (relation === undefined) return withChildren(properties, kept)
  const edges = kept.filter(
      (c) => typeof c !== 'string' && (c.name === 'w:headerReference' || c.name === 'w:footerReference'),
    ),
    rest = kept.filter((c) => !edges.includes(c))
  return withChildren(properties, [...edges, element(name, { 'w:type': pages, 'r:id': relation }), ...rest])
}
export function sectionNumberAt(doc: DocReader, block: BlockId): number | undefined {
  const story = doc.storyOf(block)
  if (story === doc.body)
    return sectionOf(doc, readBlockId(story.pathTo(block)[0]?.attributes['k']) ?? null)?.number ?? 1
  const shows = (section: Section): boolean =>
    edgeKinds
      .flatMap((kind) => childrenOf(section.properties, referenceName(kind)))
      .some((edge) => doc.story(doc.relation(doc.main, edge.attributes['r:id'])?.target ?? '') === story)
  return doc.sections.find(shows)?.number
}
const pageLooks = { lowerRoman: 'i', upperRoman: 'I', lowerLetter: 'a', upperLetter: 'A' } as const
export interface PageNumbering {
  readonly look: '1' | (typeof pageLooks)[keyof typeof pageLooks]
  readonly start?: number
}
export function pageNumbering(properties: Element | undefined): PageNumbering {
  const numbers = child(properties, 'w:pgNumType'),
    format = numbers?.attributes['w:fmt'],
    start = wholeOf(numbers?.attributes['w:start'])
  return {
    look: Object.entries(pageLooks).find(([name]) => name === format)?.[1] ?? '1',
    ...(start === undefined ? {} : { start }),
  }
}
export const evenPages = (doc: DocReader): boolean => {
  const path = doc.related('settings'),
    e = path === undefined ? undefined : child(doc.tree(path), 'w:evenAndOddHeaders')
  return e !== undefined && !['0', 'false', 'off'].includes(e.attributes['w:val'] ?? '1')
}
