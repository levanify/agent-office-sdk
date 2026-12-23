import { element, isElement, withAttributes, withChildren, type Element } from '@office/ooxml'

export type Turn = 'afterEffect' | 'withEffect'
type Clock = Readonly<Record<string, string | number | undefined>>
export const aimedAt = (number: string): Element => element('p:tgtEl', {}, [element('p:spTgt', { spid: number })])
export const waiting = (delay: number | 'indefinite', ...others: readonly Element[]): Element =>
  element('p:stCondLst', {}, [element('p:cond', { delay }), ...others])
export const holding = (clock: Clock, start: Element, inside: readonly Element[]): Element =>
  element('p:par', {}, [element('p:cTn', { fill: 'hold', ...clock }, [start, element('p:childTnLst', {}, inside)])])
export function numbered(tree: Element): Element {
  let next = 1
  const walk = (one: Element): Element => {
    const own = one.name === 'p:cTn' ? withAttributes(one, { id: next++ }) : one
    return withChildren(
      own,
      own.children.map((inside) => (isElement(inside) ? walk(inside) : inside)),
    )
  }
  return walk(tree)
}
