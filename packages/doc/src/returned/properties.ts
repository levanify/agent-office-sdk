import { child, elementsOf, withChildren, type Element } from '@office/ooxml'
import { childOrder } from '../model/child-order.data.ts'
import { drop, isOn, put } from '../model/tree.ts'
import { onUnlessSaid, together, trackedFormats, usualSettings, writtenByOffice } from './property-fields.data.ts'

export interface PropertyChange { readonly name: string; readonly to: Element | undefined }
const noise = /^w:rsid|^w14:(paraId|textId)$|^w:(eastAsia|cs|space)$/
const plainNumber = (text: string): string => (/^[+-]?\d*\.\d+$/.test(text) ? String(Math.round(Number(text))) : text)
export function saidBy(e: Element | undefined): string {
  if (e === undefined) return ''
  const value = e.attributes['w:val'], own = Object.entries(e.attributes).filter(([name, v]) => name !== 'w:val' && !noise.test(name) && v !== '' && !(name === 'w:type' && v === 'dxa') && !(v === 'auto' && name === 'w:color')).map(([name, v]) => `${name}=${plainNumber(v)}`).sort()
  const inside = elementsOf(e).map((c) => [c.name, saidBy(c)] as const).filter(([, text]) => text !== '').map(([name, text]) => `${name}(${text})`).sort(), whole = [...own, ...inside]
  if (whole.length === 0 && (value === undefined || /^(1|true|on)$/.test(value))) return e.children.length > 0 ? '' : onUnlessSaid.has(e.name) ? '' : 'on'
  if (value !== undefined && !isOn(value) && whole.length === 0) return onUnlessSaid.has(e.name) ? 'off' : ''
  const said = [...(value === undefined || value === 'clear' || value === 'nil' ? [] : [value]), ...whole].join(' ')
  return usualSettings.get(e.name) === said ? '' : said
}
export const signed = (e: Element | undefined): string => (e === undefined ? '' : `${e.attributes['w:author'] ?? ''}|${(e.attributes['w:date'] ?? '').slice(0, 16)}`)

export function propertyChanges(gave: Element | undefined, came: Element | undefined, isSame: (name: string) => boolean | undefined, looksSame: (name: string) => boolean | undefined): readonly PropertyChange[] {
  if (gave === came) return []
  const names = new Set([...(gave === undefined ? [] : elementsOf(gave)), ...(came === undefined ? [] : elementsOf(came))].map((c) => c.name)), out: PropertyChange[] = []
  for (const name of names) {
    if (writtenByOffice.has(name)) continue
    const before = child(gave, name), to = child(came, name), alike = trackedFormats.has(name) ? signed(before) === signed(to) : isSame(name) ?? (saidBy(before) === saidBy(to) || looksSame(name) === true)
    if (alike) continue
    out.push({ name, to }, ...(together.get(name) ?? []).map((other) => ({ name: other, to: child(came, other) })))
  }
  return out
}
export function withChanges(properties: Element, changes: readonly PropertyChange[], translated: (e: Element) => Element | undefined): Element {
  let next = properties
  for (const { name, to } of changes) {
    const wanted = to === undefined ? undefined : translated(to)
    if (wanted === undefined) next = drop(next, name)
    else if (childOrder.get(next.name)?.includes(name) === true) next = put(next, wanted)
    else next = withChildren(drop(next, name), [...drop(next, name).children, wanted])
  }
  return next
}
export const sameFields = <T extends object>(a: T, b: T, names: readonly (keyof T)[] | undefined): boolean | undefined => names?.every((name) => JSON.stringify(a[name] ?? null) === JSON.stringify(b[name] ?? null))
