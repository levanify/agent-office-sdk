import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import type { ShapeId } from './ids.ts'
import { numberOfShape } from './shape-tree.ts'
import { shapesOn, type ShapeView } from './shapes.ts'

const uri = 'urn:agent-office:reading-order:1'
const isOrder = (extension: Element): boolean => extension.attributes['uri'] === uri

export const listedNumbers = (slide: Element | undefined): string | undefined => {
  const list = child(slide, 'p:extLst'),
    own = list === undefined ? undefined : elementsOf(list).find(isOrder)
  return child(own, 'ao:readingOrder')?.attributes['shapes']
}
export function withListedNumbers(slide: Element, numbers: string | undefined): Element {
  const list = child(slide, 'p:extLst'),
    others = list === undefined ? [] : elementsOf(list).filter((e) => !isOrder(e)),
    own =
      numbers === undefined
        ? []
        : [element('p:ext', { uri }, [element('ao:readingOrder', { 'xmlns:ao': uri, shapes: numbers })])]
  const next = [...others, ...own],
    rest = slide.children.filter((c) => c !== list)
  return withChildren(slide, next.length === 0 ? rest : [...rest, withChildren(list ?? element('p:extLst'), next)])
}

const numbersIn = (slide: Element | undefined): readonly string[] =>
  (listedNumbers(slide) ?? '').split(' ').filter((n) => n !== '')
export function shapesRead(slide: Element | undefined): readonly ShapeView[] {
  const all = shapesOn(slide),
    numbers = numbersIn(slide)
  if (numbers.length === 0) return all
  const rank = new Map(numbers.map((number, i) => [number, i])),
    families = new Map<ShapeId | undefined, ShapeView[]>()
  for (const shape of all) families.set(shape.seat.group, [...(families.get(shape.seat.group) ?? []), shape])
  const place = (shape: ShapeView): number => rank.get(numberOfShape(shape.element)) ?? numbers.length
  const inside = (group: ShapeId | undefined): readonly ShapeView[] =>
    (families.get(group) ?? [])
      .toSorted((a, b) => place(a) - place(b))
      .flatMap((shape) => [shape, ...(shape.kind === 'group' ? inside(shape.id) : [])])
  return inside(undefined)
}
export function relisted(slide: Element, chosen: readonly ShapeView[], how: 'listed' | 'painted'): string | undefined {
  const there = new Set(shapesOn(slide).map((s) => numberOfShape(s.element))),
    named = chosen.map((s) => numberOfShape(s.element)),
    rest = numbersIn(slide).filter((number) => there.has(number) && !named.includes(number)),
    next = how === 'listed' ? [...named, ...rest] : rest
  return next.length === 0 ? undefined : next.join(' ')
}
