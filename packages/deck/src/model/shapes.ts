import { at, child, elementsOf, type Element } from '@office/ooxml'
import type { ShapeId } from './ids.ts'
import { aboutShape, everyShape, shownChoice, type Seat } from './shape-tree.ts'

export const shapeKinds = ['text', 'shape', 'picture', 'table', 'chart', 'group', 'line', 'kept'] as const
export type ShapeKind = (typeof shapeKinds)[number]
export interface ShapeView {
  readonly id: ShapeId
  readonly kind: ShapeKind
  readonly name: string
  readonly description: string
  readonly hidden: boolean
  readonly element: Element
  readonly shown: Element
  readonly seat: Seat
  readonly groups: readonly Element[]
}
export const dataKind = (frame: Element): string => at(frame, 'a:graphic', 'a:graphicData')?.attributes['uri'] ?? ''
export const isPlainText = (shape: Element): boolean => at(shape, 'p:nvSpPr', 'p:cNvSpPr')?.attributes['txBox'] === '1'
export function kindOf(shown: Element): ShapeKind {
  if (shown.name === 'p:sp') return isPlainText(shown) ? 'text' : 'shape'
  if (shown.name === 'p:pic') return 'picture'
  if (shown.name === 'p:grpSp') return 'group'
  if (shown.name === 'p:cxnSp') return 'line'
  if (shown.name !== 'p:graphicFrame') return 'kept'
  const uri = dataKind(shown)
  return uri.endsWith('/table') ? 'table' : uri.endsWith('/chart') || uri.endsWith('/chartex') ? 'chart' : 'kept'
}
export function shapesOn(slide: Element | undefined): readonly ShapeView[] {
  return everyShape(slide).map(({ element, id, seat, groups }) => {
    const shown = shownChoice(element) ?? element, about = aboutShape(element)
    const kind = kindOf(shown)
    return { id, kind: element.name === 'mc:AlternateContent' && kind !== 'chart' ? 'kept' : kind, name: about?.attributes['name'] ?? '', description: about?.attributes['descr'] ?? '', hidden: about?.attributes['hidden'] === '1', element, shown, seat, groups }
  })
}
export const shapeOn = (slide: Element | undefined, id: ShapeId): ShapeView | undefined => shapesOn(slide).find((s) => s.id === id)
export const placeholderOf = (shape: Element | undefined): Element | undefined => {
  const about = shape === undefined ? undefined : elementsOf(shape).find((c) => c.name.startsWith('p:nv') && c.name.endsWith('Pr'))
  return at(about, 'p:nvPr', 'p:ph')
}
export const textBodyOf = (shape: Element | undefined): Element | undefined => child(shape, 'p:txBody')
export const chartReference = (shown: Element): string | undefined => { const data = at(shown, 'a:graphic', 'a:graphicData'); return data === undefined ? undefined : elementsOf(data).find((e) => e.name === 'c:chart' || e.name === 'cx:chart')?.attributes['r:id'] }
