import { child, element, elementsOf, withChild, withChildren, type Element } from '@office/ooxml'
import { slideAddress } from './address.ts'
import type { DeckReader } from './deck.ts'
import { order } from './order.data.ts'
import { kindOfRelation, readReference, referenceTo, relationTypes } from './relations.ts'
import { aboutShape } from './shape-tree.ts'
import type { SlideEntry } from './slides.ts'

export type NavigationAction =
  { readonly slide: string } | { readonly return: true } | { readonly sequence: readonly string[] }
export interface Navigation {
  readonly click?: NavigationAction
  readonly hover?: NavigationAction
}
export const lastViewed = 'ppaction://hlinkshowjump?jump=lastslideviewed'
export const slideJump = 'ppaction://hlinksldjump'
function slideFor(deck: DeckReader, node: Element): SlideEntry | undefined {
  const ref = readReference(node.attributes['r:id'])
  return ref === undefined || ref.external || kindOfRelation(ref.type) !== 'slide'
    ? undefined
    : deck.slides.find((s) => s.path === ref.target)
}
function showsIn(tree: Element | undefined): readonly Element[] {
  const list = child(tree, 'p:custShowLst')
  return list === undefined ? [] : elementsOf(list).filter((e) => e.name === 'p:custShow')
}
function actionFor(deck: DeckReader, link: Element | undefined): NavigationAction | undefined {
  if (link === undefined) return undefined
  const action = link.attributes['action']
  if (action === lastViewed) return { return: true }
  if (action === slideJump) {
    const target = slideFor(deck, link)
    return target === undefined ? undefined : { slide: slideAddress(deck, target) }
  }
  const id = /^ppaction:\/\/customshow\?id=(\d+)&return=(?:true|1)$/i.exec(action ?? '')?.[1]
  if (id === undefined) return undefined
  const matches = showsIn(deck.tree(deck.main)).filter((e) => e.attributes['id'] === id)
  const members = matches.length === 1 ? child(matches[0], 'p:sldLst') : undefined
  if (members === undefined) return undefined
  const sequence: string[] = []
  for (const member of elementsOf(members)) {
    if (member.name !== 'p:sld') continue
    const target = slideFor(deck, member)
    if (target !== undefined) sequence.push(slideAddress(deck, target))
  }
  return sequence.length === 0 ? undefined : { sequence }
}
export function navigationFor(deck: DeckReader, shape: Element): { readonly navigation?: Navigation } {
  const about = aboutShape(shape),
    click = actionFor(deck, child(about, 'a:hlinkClick')),
    hover = actionFor(deck, child(about, 'a:hlinkHover'))
  return click === undefined && hover === undefined
    ? {}
    : { navigation: { ...(click === undefined ? {} : { click }), ...(hover === undefined ? {} : { hover }) } }
}

export function withSequence(
  tree: Element,
  slides: readonly SlideEntry[],
): { readonly action: string; readonly tree: Element } {
  const shows = showsIn(tree),
    list = child(tree, 'p:custShowLst') ?? element('p:custShowLst')
  const ids = new Set(shows.map((e) => Number(e.attributes['id']))),
    names = new Set(shows.map((e) => e.attributes['name']))
  let id = 1
  while (ids.has(id) || names.has('Sequence ' + id)) id++
  const members = slides.map((slide) => element('p:sld', { 'r:id': referenceTo(relationTypes.slide, slide.path) }))
  const show = element('p:custShow', { id, name: 'Sequence ' + id }, [element('p:sldLst', {}, members)])
  return {
    action: 'ppaction://customshow?id=' + id + '&return=true',
    tree: withChild(tree, withChildren(list, [...list.children, show]), order.presentation),
  }
}
