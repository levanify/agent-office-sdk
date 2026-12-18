import { elementsOf, type Element } from '@office/ooxml'

export interface Quiet { readonly elements?: ReadonlySet<string>; readonly attributes: (name: string, of: string) => boolean; readonly words?: ReadonlySet<string> }
const local = (name: string): string => name.slice(name.indexOf(':') + 1), plain = (value: string): string => (value === 'true' ? '1' : value === 'false' ? '0' : value)
export function meaningOf(e: Element, quiet: Quiet): unknown {
  const attributes = Object.entries(e.attributes).flatMap(([name, value]) => (name.startsWith('xmlns') || quiet.attributes(name, e.name) ? [] : [[name, plain(value)] as const])).sort(([a], [b]) => (a < b ? -1 : 1))
  const words = quiet.words?.has(local(e.name)) === true ? '' : e.children.filter((c) => typeof c === 'string').join('').trim()
  return [local(e.name), attributes, words, elementsOf(e).filter((c) => quiet.elements?.has(local(c.name)) !== true).map((c) => meaningOf(c, quiet))]
}
