import type { Element } from './element.ts'
import { strictNamespaces } from './prefixes.data.ts'

const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006', instance = 'http://www.w3.org/2001/XMLSchema-instance'
export type NamedIn = 'prefixes' | 'names' | 'kind'
const lists: ReadonlyMap<string, NamedIn> = new Map<string, NamedIn>([
  [`${compatibility} Ignorable`, 'prefixes'], [`${compatibility} MustUnderstand`, 'prefixes'], [`${compatibility} ProcessContent`, 'names'], [`${compatibility} PreserveElements`, 'names'], [`${compatibility} PreserveAttributes`, 'names'], [`${instance} type`, 'kind'],
])
export const namesIn = (holder: string, uri: string, name: string): NamedIn | undefined => (uri === '' && name === 'Requires' && holder === `${compatibility} Choice` ? 'prefixes' : lists.get(`${uri} ${name}`))

export type Scope = ReadonlyMap<string, string>
export const outside: ReadonlyMap<string, string> = new Map()
export const transitional = (uri: string): string => strictNamespaces.get(uri) ?? uri
export function scopeIn(e: Element, outer: Scope): Scope {
  const own = Object.entries(e.attributes).flatMap(([name, value]): readonly (readonly [string, string])[] => (name === 'xmlns' ? [['', transitional(value)]] : name.startsWith('xmlns:') ? [[name.slice(6), transitional(value)]] : []))
  return own.length === 0 ? outer : new Map([...outer, ...own])
}
export interface Name { readonly prefix: string; readonly local: string }
export function nameOf(name: string): Name { const mark = name.indexOf(':'); return { prefix: name.slice(0, Math.max(0, mark)), local: name.slice(mark + 1) } }
export const isDeclaration = (name: string): boolean => name === 'xmlns' || name.startsWith('xmlns:')
