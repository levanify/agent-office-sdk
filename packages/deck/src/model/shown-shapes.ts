import { isHiddenObject } from '@office/draw'
import { at, child, childrenOf, elementsOf, everyElement, flagAt, isElement, mapElements, numberAt, withChildren, type Element } from '@office/ooxml'
import { toPoints } from './ids.ts'
import { onSlide, outline, readTransform, transformOf } from './position.ts'
import { aboutShape, isShape, shownChoice, treeRoot } from './shape-tree.ts'
import { placeholderOf } from './shapes.ts'
import { isCovered } from './table-cells.ts'
import { tableIn } from './table-ids.ts'
import { bodyText } from './text-body.ts'
import { timingOf } from './timing.ts'
import { withoutWords } from './unseen-words.ts'

export interface SlideSize { readonly width: number; readonly height: number }
interface Reach { readonly across: number; readonly down: number }
const usualSize = 18, largestInherited = 60, lineHeight = 1.5, thinLine = 2

function textReach(body: Element | undefined, width: number, height: number, size: number): Reach {
  const text = bodyText(body)
  if (text === '') return { across: 0, down: 0 }
  const own = Math.max(...[...everyElement(body ?? { name: '', attributes: {}, children: [] })].flatMap((e) => { const points = numberAt(e, 'sz'); return points === undefined ? [] : [points / 100] }), 0), largest = own === 0 ? size : own
  const settings = child(body, 'a:bodyPr'), lines = text.split(/[\n\v]/), wide = settings?.attributes['wrap'] === 'none', turned = !['horz', undefined].includes(settings?.attributes['vert'])
  const along = Math.max(1, turned ? height : width), long = wide ? Math.max(...lines.map((l) => l.length)) * largest : 0, deep = lines.reduce((sum, l) => sum + (wide ? 1 : Math.ceil(l.length * largest / along) + 1), 0) * largest * lineHeight
  return turned ? { across: Math.max(0, deep - width), down: Math.max(0, long - height) } : { across: Math.max(0, long - width), down: Math.max(0, deep - height) }
}
function tableReach(table: Element, height: number): Reach {
  const widths = childrenOf(child(table, 'a:tblGrid'), 'a:gridCol').map((c) => toPoints(numberAt(c, 'w') ?? 0))
  const deep = childrenOf(table, 'a:tr').reduce((sum, row) => { const own = toPoints(numberAt(row, 'h') ?? 0); return sum + own + Math.max(0, ...childrenOf(row, 'a:tc').map((c, i) => textReach(child(c, 'a:txBody'), widths[i] ?? 1, own, usualSize).down)) }, 0)
  return { across: 0, down: Math.max(0, deep - height) }
}
const effectReach = (shape: Element): number => [...everyElement(shape)].reduce((sum, e) => sum + (e.name === 'a:ln' ? numberAt(e, 'w') ?? 0 : (numberAt(e, 'blurRad') ?? 0) + (numberAt(e, 'dist') ?? 0) + (e.name === 'a:glow' ? numberAt(e, 'rad') ?? 0 : 0)) / 12_700, thinLine)

function isBeside(shape: Element, groups: readonly Element[], size: SlideSize): boolean {
  const shown = shownChoice(shape), transform = shown === undefined ? undefined : transformOf(shown)
  if (shown === undefined || transform === undefined) return false
  const place = onSlide(readTransform(transform), groups), box = outline(place), table = tableIn(shown), extra = effectReach(shown)
  const { across, down } = table === undefined ? textReach(child(shown, 'p:txBody'), place.width, place.height, placeholderOf(shown) === undefined ? usualSize : largestInherited) : tableReach(table, place.height), more = place.rotation === 0 ? { across, down } : { across: across + down, down: across + down }
  return box.x + box.width + more.across + extra < 0 || box.x - more.across - extra > size.width || box.y + box.height + more.down + extra < 0 || box.y - more.down - extra > size.height
}
export const isHiddenShape = (shape: Element): boolean => isHiddenObject(shape) || flagAt(aboutShape(shape), 'hidden') === true
export const movedNumbers = (slide: Element): ReadonlySet<string> => { const timing = timingOf(slide); return new Set(timing === undefined ? [] : [...everyElement(timing)].flatMap((e) => e.attributes['spid'] ?? [])) }
const isMoved = (shape: Element, moved: ReadonlySet<string>): boolean => moved.has(aboutShape(shape)?.attributes['id'] ?? '')

function isShownInside(shape: Element, groups: readonly Element[], size: SlideSize, moved: ReadonlySet<string>, movesAlong: boolean): boolean {
  if (isHiddenShape(shape)) return false
  const moves = movesAlong || isMoved(shape, moved)
  return shape.name === 'p:grpSp' ? elementsOf(shape).filter(isShape).every((s) => isShownInside(s, [...groups, shape], size, moved, moves)) : moves || !isBeside(shape, groups, size)
}
export const isWhollyShown = (shape: Element, groups: readonly Element[], size: SlideSize, moved: ReadonlySet<string>): boolean => !groups.some(isHiddenShape) && isShownInside(shape, groups, size, moved, groups.some((g) => isMoved(g, moved)))

export function isPartlyShown(shape: Element, groups: readonly Element[], size: SlideSize, moved: ReadonlySet<string>): boolean {
  const inside = shape.name === 'p:grpSp' ? elementsOf(shape).filter(isShape) : []
  return inside.length === 0 ? isWhollyShown(shape, groups, size, moved) : !isHiddenShape(shape) && inside.some((s) => isPartlyShown(s, [...groups, shape], size, moved))
}

const hasWords = (cell: Element): boolean => bodyText(child(cell, 'a:txBody')) !== ''
export const isSilent = (e: Element): boolean => e.name === 'a:tc' && isCovered(e) && hasWords(e)
const emptied = (cell: Element): Element => mapElements(cell, (e) => (e.name !== 'a:p' ? e : withChildren(e, e.children.filter((c) => isElement(c) && (c.name === 'a:pPr' || c.name === 'a:endParaRPr')))))

export function withoutUnseen(slide: Element, size: SlideSize): Element {
  const moved = movedNumbers(slide), root = treeRoot(slide)
  if (root === undefined) return slide
  const walk = (parent: Element, groups: readonly Element[], movesAlong: boolean): Element => withChildren(parent, parent.children.flatMap((c) => {
    if (!isElement(c) || !isShape(c)) return [c]
    if (isHiddenShape(c)) return []
    if (placeholderOf(c) !== undefined && slide.name !== 'p:sld') return [withoutWords(c)]
    const moves = movesAlong || isMoved(c, moved)
    if (c.name !== 'p:grpSp') return !moves && isBeside(c, groups, size) ? [] : [c]
    const next = walk(c, [...groups, c], moves)
    return elementsOf(next).some(isShape) || !elementsOf(c).some(isShape) ? [next] : []
  }))
  const content = at(slide, 'p:cSld'), shown = walk(root, [], false)
  const seen = withChildren(slide, slide.children.map((c) => (c !== content ? c : withChildren(content, content.children.map((d) => (d === root ? shown : d))))))
  return mapElements(seen, (e) => (isSilent(e) ? emptied(e) : e))
}
export const showsAll = (slide: Element, size: SlideSize): boolean => {
  const moved = movedNumbers(slide), root = treeRoot(slide)
  return root === undefined || elementsOf(root).filter(isShape).every((s) => isWhollyShown(s, [], size, moved)) && ![...everyElement(slide)].some(isSilent)
}
