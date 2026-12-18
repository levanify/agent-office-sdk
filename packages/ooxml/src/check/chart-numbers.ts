import { attribute, mapElements, withAttributes, type Element } from '../xml/element.ts'
import { chartNumbers } from './chart-numbers.data.ts'

const numeral = /^\s*[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?%?\s*$/
const numberOf = (e: Element): number | undefined => { const said = attribute(e, 'val'); return said === undefined || !numeral.test(said) ? undefined : Number(said.replace('%', '')) }
export function wrongNumber(e: Element): string | undefined {
  const limit = chartNumbers.get(e.name), said = attribute(e, 'val'), n = numberOf(e)
  if (limit === undefined || said === undefined) return undefined
  return n === undefined || n < limit.least || n > limit.most || (limit.whole && !/^\s*[-+]?\d+%?\s*$/.test(said)) ? `${e.name} is ${said}, and has to be a ${limit.whole ? 'whole ' : ''}number between ${limit.least} and ${limit.most}` : undefined
}
const named: ReadonlySet<string> = new Set(['c:idx', 'c:order', 'c:ptCount', 'c:axId', 'c:crossAx'])
export const withWholeNumbers = (tree: Element): Element => mapElements(tree, (e) => {
  const limit = named.has(e.name) ? undefined : chartNumbers.get(e.name), n = limit === undefined || wrongNumber(e) === undefined ? undefined : numberOf(e)
  return limit === undefined || n === undefined ? e : withAttributes(e, { val: Math.min(limit.most, Math.max(limit.least, limit.whole ? Math.round(n) : n)) })
})
