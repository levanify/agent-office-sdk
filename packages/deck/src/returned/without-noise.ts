import { elementsOf, type Element } from '@office/ooxml'
import { alike, isRewritten, rivals, sameMeaning, valueAt } from './same-meaning.ts'

export interface Aspect { readonly attributes?: readonly string[]; readonly elements?: readonly string[]; readonly of: (e: Element | undefined, side: 'gave' | 'came') => unknown }
export interface Precision { readonly keepsItAll: boolean; readonly by: number }

export function withoutNoise(gave: Element | undefined, came: Element | undefined, aspects: readonly Aspect[], sequence: readonly string[], { keepsItAll, by }: Precision): Element | undefined {
  if (sameMeaning(gave, came)) return gave
  const name = came?.name ?? gave?.name ?? '', old: Element = gave ?? { name, attributes: {}, children: [] }, now: Element = came ?? { name, attributes: {}, children: [] }
  const stays = new Set<string>(), known = new Set<string>()
  for (const { attributes = [], elements = [], of } of aspects) {
    const names = [...attributes.map((n) => `@${n}`), ...elements]
    const asWritten = attributes.every((n) => valueAt(old, n) === valueAt(now, n)) && elements.every((n) => sameMeaning(elementsOf(old).find((c) => c.name === n), elementsOf(now).find((c) => c.name === n)))
    for (const n of names) known.add(n)
    if (asWritten || alike(of(gave, 'gave'), of(came, 'came'), by)) for (const n of names) stays.add(n)
  }
  const isOld = (n: string): boolean => stays.has(n) || !known.has(n) && !keepsItAll
  const attributes: Record<string, string> = {}
  for (const n of new Set([...Object.keys(old.attributes), ...Object.keys(now.attributes)])) {
    const value = isOld(`@${n}`) || isRewritten(n) ? old.attributes[n] : now.attributes[n]
    if (value !== undefined) attributes[n] = value
  }
  const choice = (n: string): boolean => isOld(rivals(n).find((r) => known.has(r)) ?? n)
  const children = [...elementsOf(old).filter((c) => choice(c.name)), ...elementsOf(now).filter((c) => !choice(c.name))], rank = (e: Element): number => { const at = sequence.indexOf(e.name); return at < 0 ? sequence.length : at }
  const whole: Element = { name, attributes, children: children.map((c, i) => ({ c, i })).sort((a, b) => rank(a.c) - rank(b.c) || a.i - b.i).map(({ c }) => c) }
  return gave === undefined && children.length === 0 && Object.keys(attributes).length === 0 || came === undefined && whole.children.length === 0 && Object.keys(attributes).length === 0 ? undefined : whole
}
