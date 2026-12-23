import { refuse, type Refusal } from '@office/core'
import { at, child, elementsOf, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { targetIn } from './relations.ts'
import { placeholderOf } from './shapes.ts'
import { shapeElements, treeRoot } from './shape-tree.ts'

export interface Surroundings {
  readonly path: string
  readonly slide: Element
  readonly layoutPath: string | undefined
  readonly layout: Element | undefined
  readonly masterPath: string | undefined
  readonly master: Element | undefined
  readonly theme: Element | undefined
  readonly themePath: string | undefined
  readonly main: Element | undefined
  readonly colourMap: ReadonlyMap<string, string>
}
const mapIn = (tree: Element | undefined): Element | undefined => at(tree, 'p:clrMapOvr', 'a:overrideClrMapping')
const masters: readonly string[] = ['p:sldMaster', 'p:notesMaster', 'p:handoutMaster']
export function surroundings(
  deck: Pick<DeckReader, 'tree' | 'related' | 'main'>,
  path: string,
): Surroundings | undefined {
  const slide = deck.tree(path)
  if (slide === undefined) return undefined
  const isMaster = masters.includes(slide.name),
    isLayout = slide.name === 'p:sldLayout',
    isNotes = slide.name === 'p:notes'
  const layoutPath = isMaster || isLayout || isNotes ? undefined : deck.related(path, 'slideLayout')
  const masterPath = isMaster
    ? undefined
    : isNotes
      ? deck.related(path, 'notesMaster')
      : deck.related(isLayout ? path : (layoutPath ?? ''), 'slideMaster')
  const layout = layoutPath === undefined ? undefined : deck.tree(layoutPath),
    master = masterPath === undefined ? undefined : deck.tree(masterPath)
  const owner = isMaster ? path : masterPath,
    themePath = owner === undefined ? undefined : deck.related(owner, 'theme')
  const map = mapIn(slide) ?? mapIn(layout) ?? child(isMaster ? slide : master, 'p:clrMap')
  return {
    path,
    slide,
    layoutPath,
    layout,
    masterPath,
    master,
    theme: themePath === undefined ? undefined : deck.tree(themePath),
    themePath,
    main: deck.tree(deck.main),
    colourMap: new Map(Object.entries(map?.attributes ?? {})),
  }
}

const titles: readonly string[] = ['title', 'ctrTitle'],
  feet: readonly string[] = ['dt', 'ftr', 'sldNum', 'hdr']
export const placeholderType = (ph: Element): string => ph.attributes['type'] ?? 'obj'
const family = (type: string): string => (titles.includes(type) ? 'title' : feet.includes(type) ? type : 'body')
export const textFamily = (type: string | undefined): 'title' | 'body' | 'other' =>
  type === undefined || feet.includes(type) ? 'other' : titles.includes(type) ? 'title' : 'body'
export const isFoot = (type: string): boolean => feet.includes(type)

const placeholders = (tree: Element | undefined): readonly { readonly shape: Element; readonly ph: Element }[] =>
  shapeElements(treeRoot(tree)).flatMap((shape) => {
    const ph = placeholderOf(shape)
    return ph === undefined ? [] : [{ shape, ph }]
  })
export function placeholderLike(tree: Element | undefined, ph: Element, byIndex: boolean): Element | undefined {
  const all = placeholders(tree),
    type = placeholderType(ph),
    index = ph.attributes['idx']
  const exact =
    byIndex && index !== undefined
      ? (all.find((p) => p.ph.attributes['idx'] === index && family(placeholderType(p.ph)) === family(type)) ??
        all.find((p) => p.ph.attributes['idx'] === index))
      : undefined
  return (
    exact ??
    all.find((p) => placeholderType(p.ph) === type) ??
    all.find((p) => family(placeholderType(p.ph)) === family(type))
  )?.shape
}
export interface Chain {
  readonly shapes: readonly Element[]
  readonly type: string | undefined
}
export function chainOf(around: Surroundings, shape: Element): Chain {
  const ph = placeholderOf(shape)
  if (ph === undefined) return { shapes: [shape], type: undefined }
  const inLayout = around.layout === undefined ? undefined : placeholderLike(around.layout, ph, true)
  const layoutPh = placeholderOf(inLayout),
    type = ph.attributes['type'] ?? layoutPh?.attributes['type'] ?? 'obj'
  const inMaster = around.master === undefined ? undefined : placeholderLike(around.master, layoutPh ?? ph, false)
  return { shapes: [shape, ...[inLayout, inMaster].filter((s) => s !== undefined)], type }
}
export const firstIn = <T>(chain: Chain, read: (shape: Element) => T | undefined): T | undefined => {
  for (const shape of chain.shapes) {
    const found = read(shape)
    if (found !== undefined) return found
  }
  return undefined
}
export const lookOf = (shape: Element): Element | undefined =>
  child(shape, shape.name === 'p:grpSp' ? 'p:grpSpPr' : 'p:spPr')
export interface LayoutChoice {
  readonly path: string
  readonly name: string
  readonly type: string | undefined
  readonly master: string
}
export function layoutsOf(deck: DeckReader): readonly LayoutChoice[] {
  const masters = elementsOf(
    at(deck.tree(deck.main), 'p:sldMasterIdLst') ?? { name: '', attributes: {}, children: [] },
  ).flatMap((m) => {
    const path = targetIn(m)
    return path === undefined ? [] : [path]
  })
  return masters.flatMap((master) =>
    elementsOf(at(deck.tree(master), 'p:sldLayoutIdLst') ?? { name: '', attributes: {}, children: [] }).flatMap((l) => {
      const path = targetIn(l) ?? '',
        tree = deck.tree(path)
      return tree === undefined
        ? []
        : [{ path, name: child(tree, 'p:cSld')?.attributes['name'] ?? '', type: tree.attributes['type'], master }]
    }),
  )
}
export function layoutNamed(deck: DeckReader, name: string): LayoutChoice | Refusal<'invalid'> {
  const all = layoutsOf(deck),
    found =
      all.find((l) => l.path === name) ??
      all.find((l) => l.name === name) ??
      all.find((l) => l.name.toLowerCase() === name.trim().toLowerCase())
  return (
    found ??
    refuse(
      'invalid',
      `There is no layout "${name}" in this deck. It has: ${[...new Set(all.map((l) => l.name))].join(', ')}`,
    )
  )
}
