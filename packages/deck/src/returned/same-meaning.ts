import { elementsOf, isElement, type Element, type Node } from '@office/ooxml'
import { choices, nothingWhenEmpty, rewrittenAttributes, rewrittenExtensions, usualValues } from './office-habits.data.ts'

const rewritten: ReadonlySet<string> = new Set(rewrittenAttributes), empties: ReadonlySet<string> = new Set(nothingWhenEmpty), extensions: ReadonlySet<string> = new Set(rewrittenExtensions)
export const rivals = (name: string): readonly string[] => choices.find((names) => names.some((n) => n === name)) ?? [name]
const plainValue = (value: string): string => (value === 'true' ? '1' : value === 'false' ? '0' : value.replace('purl.oclc.org/ooxml/officeDocument/relationships/', 'schemas.openxmlformats.org/officeDocument/2006/relationships/'))
export const isRewritten = (name: string): boolean => rewritten.has(name) || name.startsWith('office:') || name === 'xmlns' || name.startsWith('xmlns:') || name.startsWith('rsid')
export function valueAt(e: Element | undefined, name: string): string | undefined {
  const value = e?.attributes[name]
  return value === undefined ? usualValues[e?.name ?? '']?.[name] : plainValue(value)
}
export const isRewrittenExtension = (e: Element): boolean => e.name.endsWith(':ext') && extensions.has((e.attributes['uri'] ?? '').toUpperCase())

const joined = (runs: readonly Element[]): readonly Element[] => {
  const out: { readonly e: Element; readonly look: string; readonly text: string }[] = []
  for (const e of runs) {
    const look = e.name === 'a:r' ? JSON.stringify(elementsOf(e).filter((c) => c.name === 'a:rPr')) : '', last = out.at(-1), text = elementsOf(e).filter((c) => c.name === 'a:t').flatMap((t) => t.children.filter((c) => typeof c === 'string')).join('')
    if (e.name === 'a:r' && last?.e.name === 'a:r' && last.look === look) out[out.length - 1] = { ...last, text: last.text + text }
    else out.push({ e, look, text })
  }
  return out.filter(({ e, text }) => e.name !== 'a:r' || text !== '').map(({ e, text }) => (e.name !== 'a:r' ? e : { ...e, children: [...elementsOf(e).filter((c) => c.name === 'a:rPr'), { name: 'a:t', attributes: {}, children: [text] }] }))
}
function plainChildren(e: Element): readonly Node[] {
  const children = e.children.flatMap((c): readonly Node[] => { const plain = isElement(c) ? plainForm(c) : c; return plain === undefined ? [] : [plain] })
  if (e.name !== 'a:p') return children
  const inside = children.filter(isElement), runs = joined(inside.filter((c) => c.name !== 'a:pPr' && c.name !== 'a:endParaRPr'))
  return [...inside.filter((c) => c.name === 'a:pPr'), ...runs, ...(runs.length > 0 ? [] : inside.filter((c) => c.name === 'a:endParaRPr'))]
}
function plainForm(e: Element): Element | undefined {
  if (isRewrittenExtension(e)) return undefined
  const usually = usualValues[e.name], attributes: [string, string][] = []
  for (const name of Object.keys(e.attributes).sort()) {
    const value = plainValue(e.attributes[name] ?? '')
    if (!isRewritten(name) && usually?.[name] !== value) attributes.push([name, value])
  }
  const children = plainChildren(e)
  return attributes.length === 0 && children.length === 0 && empties.has(e.name) ? undefined : { name: e.name, attributes: Object.fromEntries(attributes), children }
}
export const meaning = (e: Element | undefined): string => { const plain = e === undefined ? undefined : plainForm(e); return plain === undefined ? '' : JSON.stringify(plain) }
export const sameMeaning = (a: Element | undefined, b: Element | undefined): boolean => a === b || meaning(a) === meaning(b)

const colour = /^#[0-9a-fA-F]{6}$/
const channels = (hex: string): readonly number[] => [1, 3, 5].map((n) => Number.parseInt(hex.slice(n, n + 2), 16))
export function alike(a: unknown, b: unknown, by: number): boolean {
  if (a === b) return true
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= by
  if (typeof a === 'string' && typeof b === 'string') { const other = channels(b); return by > 0 && colour.test(a) && colour.test(b) && channels(a).every((n, i) => Math.abs(n - (other[i] ?? 0)) <= 3) }
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false
  const left = new Map(Object.entries(a)), right = new Map(Object.entries(b))
  return [...new Set([...left.keys(), ...right.keys()])].every((key) => alike(left.get(key), right.get(key), by))
}
