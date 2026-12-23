import { attribute, elementsOf, type Element } from '@office/ooxml'

export type Names = ReadonlyMap<string, string>
export interface Placed {
  readonly element: Element
  readonly names: Names
  readonly space: string
  readonly local: string
}
const xml = 'http://www.w3.org/XML/1998/namespace'
const parted = (name: string): readonly [string, string] => {
  const at = name.indexOf(':')
  return at < 0 ? ['', name] : [name.slice(0, at), name.slice(at + 1)]
}
const isDeclared = (name: string): boolean => name === 'xmlns' || name.startsWith('xmlns:')
function namesOf(element: Element, outer: Names): Names {
  const own = Object.entries(element.attributes).filter(([name]) => isDeclared(name))
  return own.length === 0 ? outer : new Map([...outer, ...own.map(([name, uri]) => [name.slice(6), uri] as const)])
}
export function placedIn(element: Element, outer: Names = new Map([['xml', xml]])): Placed {
  const names = namesOf(element, outer),
    [prefix, local] = parted(element.name)
  return { element, names, space: names.get(prefix) ?? '', local }
}
export const within = (parent: Placed): readonly Placed[] =>
  elementsOf(parent.element).map((element) => placedIn(element, parent.names))
export const named = (parent: Placed | undefined, space: string, local: string): readonly Placed[] =>
  parent === undefined ? [] : within(parent).filter((one) => one.space === space && one.local === local)

const inText = (text: string): string =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('\r', '&#xD;')
const inValue = (text: string): string =>
  text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('"', '&quot;')
    .replaceAll('\t', '&#x9;')
    .replaceAll('\n', '&#xA;')
    .replaceAll('\r', '&#xD;')
const before = (a: string, b: string): number => (a < b ? -1 : a > b ? 1 : 0)
export function canonicalText({ element, names }: Placed, said: Names = new Map([['xml', xml]])): string {
  const spaces = [...names]
      .filter(([prefix, uri]) => (said.get(prefix) ?? '') !== uri)
      .sort(([a], [b]) => before(a, b))
      .map(([prefix, uri]) => ` ${prefix === '' ? 'xmlns' : `xmlns:${prefix}`}="${inValue(uri)}"`),
    attributes = Object.entries(element.attributes)
      .filter(([name]) => !isDeclared(name))
      .map(([name, value]) => {
        const [prefix, local] = parted(name)
        return { name, value, local, space: prefix === '' ? '' : (names.get(prefix) ?? '') }
      })
      .sort((a, b) => (a.space === b.space ? before(a.local, b.local) : before(a.space, b.space)))
      .map(({ name, value }) => ` ${name}="${inValue(value)}"`),
    children = element.children.map((child) =>
      typeof child === 'string' ? inText(child) : canonicalText(placedIn(child, names), names),
    )
  return `<${element.name}${spaces.join('')}${attributes.join('')}>${children.join('')}</${element.name}>`
}

const relations = 'http://schemas.openxmlformats.org/package/2006/relationships'
export function chosenRelations(root: Element, ids: ReadonlySet<string>, types: ReadonlySet<string>): string {
  const top = placedIn(root),
    nameOf = ({ element, space, local }: Placed): string => (space === relations ? local : element.name)
  const chosen = within(top)
    .filter(({ element: one }) => ids.has(attribute(one, 'Id') ?? '') || types.has(attribute(one, 'Type') ?? ''))
    .sort((a, b) => before(attribute(a.element, 'Id') ?? '', attribute(b.element, 'Id') ?? ''))
    .map((one) => ({
      name: nameOf(one),
      attributes: { TargetMode: 'Internal', ...one.element.attributes },
      children: [],
    }))
  return canonicalText(placedIn({ name: nameOf(top), attributes: { xmlns: top.space }, children: chosen }))
}
