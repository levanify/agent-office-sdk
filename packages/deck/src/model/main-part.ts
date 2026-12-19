import { element, elementsOf, isElement, withChild, withChildren, without, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { order } from './order.data.ts'
import type { Part } from './parts.ts'
import { readReference, referenceTo, referencesIn, relationTypes } from './relations.ts'
import type { SlideEntry } from './slides.ts'

const sectionsUri = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}', sectionsName = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
export const contentTypes = '[Content_Types].xml'
export const rootPart = ''

export function slideNumbers(slides: readonly SlideEntry[]): ReadonlyMap<string, number> {
  const taken = new Set(slides.flatMap((s) => (s.number === undefined ? [] : [Number(s.number)])))
  let next = Math.max(255, ...taken) + 1
  return new Map(slides.map((s) => [s.id, s.number ?? next++]))
}
function withSections(tree: Element, deck: DeckReader, numbers: ReadonlyMap<string, number>): Element {
  const extensions = elementsOf(tree).find((e) => e.name === 'p:extLst')
  const others = extensions === undefined ? [] : elementsOf(extensions).filter((e) => e.attributes['uri'] !== sectionsUri)
  if (deck.sections.length === 0) return extensions === undefined || others.length === elementsOf(extensions).length ? tree : others.length === 0 ? without(tree, 'p:extLst') : withChild(tree, withChildren(extensions, others), order.presentation)
  const before = extensions === undefined ? [] : elementsOf(extensions).flatMap(elementsOf).filter((e) => e.name === 'p14:sectionLst').flatMap(elementsOf)
  const slidesOf = (id: string): readonly string[] => deck.slides.filter((s) => s.section === id).map((s) => String(numbers.get(s.id)))
  const same = before.length === deck.sections.length && before.every((e, i) => e.attributes['id'] === deck.sections[i]?.id && e.attributes['name'] === deck.sections[i]?.name && elementsOf(e).filter((l) => l.name === 'p14:sldIdLst').flatMap(elementsOf).map((x) => x.attributes['id']).join() === slidesOf(e.attributes['id'] ?? '').join())
  if (same) return tree
  const list = element('p14:sectionLst', { 'xmlns:p14': sectionsName }, deck.sections.map((section) => element('p14:section', { name: section.name, id: section.id }, [
    element('p14:sldIdLst', {}, slidesOf(section.id).map((id) => element('p14:sldId', { id }))),
  ])))
  const ext = element('p:ext', { uri: sectionsUri }, [list])
  const whole = elementsOf(tree).some((e) => e.name === 'p:notesSz') ? tree : withChild(tree, element('p:notesSz', { cx: 6_858_000, cy: 9_144_000 }), order.presentation)
  return withChild(whole, withChildren(extensions ?? element('p:extLst'), extensions === undefined ? [ext] : elementsOf(extensions).some((e) => e.attributes['uri'] === sectionsUri) ? elementsOf(extensions).map((e) => (e.attributes['uri'] === sectionsUri ? ext : e)) : [ext, ...others]), order.presentation)
}
export function mainTree(deck: DeckReader, numbers = slideNumbers(deck.slides)): Element {
  const tree = deck.tree(deck.main) ?? element('p:presentation'), list = elementsOf(tree).find((e) => e.name === 'p:sldIdLst')
  const known = new Map((list === undefined ? [] : elementsOf(list)).flatMap((e) => { const r = readReference(e.attributes['r:id']); return r === undefined ? [] : [[r.target, e] as const] }))
  const ids = deck.slides.map((s) => known.get(s.path) ?? element('p:sldId', { id: numbers.get(s.id), 'r:id': referenceTo(relationTypes.slide, s.path) }))
  const now = list === undefined ? [] : elementsOf(list).filter((e) => e.name === 'p:sldId')
  if (ids.length === now.length && ids.every((e, i) => e === now[i])) return withoutLostSlides(withSections(tree, deck, numbers), deck)
  const rest = list === undefined ? [] : elementsOf(list).filter((e) => e.name !== 'p:sldId')
  const next = ids.length === 0 ? without(tree, 'p:sldIdLst') : withChild(tree, withChildren(list ?? element('p:sldIdLst'), [...ids, ...rest]), order.presentation)
  return withoutLostSlides(withSections(next, deck, numbers), deck)
}
function withoutLostSlides(tree: Element, deck: DeckReader): Element {
  const here = new Set<string>(deck.slides.map((s) => s.path))
  const shows = elementsOf(tree).find((e) => e.name === 'p:custShowLst')
  return shows === undefined ? tree : withChild(tree, withChildren(shows, elementsOf(shows).map((show) => withChildren(show, show.children.map((c) => (!isElement(c) || c.name !== 'p:sldLst' ? c : withChildren(c, elementsOf(c).filter((s) => here.has(readReference(s.attributes['r:id'])?.target ?? '')))))))), order.presentation)
}
export const targetsOf = (part: Part): readonly string[] => [...part.relations.filter((r) => !r.external && (part.content.kind === 'bytes' || !r.referenced)).map((r) => r.target), ...(part.content.kind === 'tree' ? referencesIn(part.content.tree).filter((r) => !r.external).map((r) => r.target) : [])]
