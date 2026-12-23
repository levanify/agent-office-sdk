import { posix } from 'node:path'
import { plainXml, type PlainElement } from '../../src/engines/plain-xml.ts'
import { unzip } from './unzip.ts'

export type Scalar = string | number | boolean
export type Facts = ReadonlyMap<string, Scalar>
export interface Link {
  readonly id: string
  readonly kind: string
  readonly target: string
  readonly outside: boolean
}
export const local = (name: string): string => name.slice(name.lastIndexOf('|') + 1)
export const attribute = (element: PlainElement | undefined, name: string): string | undefined => {
  for (const [its, value] of element?.attributes ?? []) if (local(its) === name) return value
  return undefined
}
export const elements = (element: PlainElement | undefined): readonly PlainElement[] =>
  (element?.children ?? []).flatMap((one) => (typeof one === 'string' ? [] : [one]))
export const children = (element: PlainElement | undefined, name: string): readonly PlainElement[] =>
  elements(element).filter((one) => local(one.name) === name)
export const child = (element: PlainElement | undefined, ...path: readonly string[]): PlainElement | undefined =>
  path.reduce<PlainElement | undefined>((at, name) => children(at, name)[0], element)
export function every(element: PlainElement | undefined, name: string): readonly PlainElement[] {
  return elements(element).flatMap((one) => [...(local(one.name) === name ? [one] : []), ...every(one, name)])
}
export const words = (element: PlainElement | undefined): string =>
  (element?.children ?? []).map((one) => (typeof one === 'string' ? one : words(one))).join('')
export const textOr = <T>(text: string, otherwise: T): string | T => (text === '' ? otherwise : text)
export const flag = (value: string | undefined): boolean => value === '1' || value === 'true' || value === 'on'
export const setting = (element: PlainElement | undefined): boolean =>
  element !== undefined && !['0', 'false', 'off', 'none'].includes(attribute(element, 'val') ?? '1')

export const columnName = (n: number): string =>
  n < 1 ? '' : columnName(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26))

export class Package {
  readonly #files: ReadonlyMap<string, Uint8Array>
  constructor(bytes: Uint8Array) {
    this.#files = unzip(bytes)
  }
  get names(): readonly string[] {
    return [...this.#files.keys()].sort()
  }
  xml(path: string): PlainElement | undefined {
    const bytes = this.#files.get(path)
    return bytes === undefined ? undefined : plainXml(bytes, new Map(this.links(path).map(({ id }) => [id, id])))
  }
  links(path: string): readonly Link[] {
    if (path.endsWith('.rels')) return []
    const folder = posix.dirname(path) === '.' ? '' : posix.dirname(path) + '/',
      own = this.xml(folder + '_rels/' + (path === '' ? '' : posix.basename(path)) + '.rels')
    return children(own, 'Relationship').map((one) => {
      const target = attribute(one, 'Target') ?? '',
        outside = attribute(one, 'TargetMode') === 'External'
      return {
        id: attribute(one, 'Id') ?? '',
        kind: (attribute(one, 'Type') ?? '').split('/').at(-1) ?? '',
        target: outside ? target : target.startsWith('/') ? target.slice(1) : posix.normalize(folder + target),
        outside,
      }
    })
  }
  linked(path: string, kind: string): readonly string[] {
    return this.links(path)
      .filter((one) => one.kind === kind && !one.outside)
      .map((one) => one.target)
  }
  target(path: string, id: string | undefined): string | undefined {
    return this.links(path).find((one) => one.id === id)?.target
  }
  main(): string {
    return this.linked('', 'officeDocument')[0] ?? ''
  }
}
export class Noted {
  readonly #facts = new Map<string, Scalar>()
  get facts(): Facts {
    return this.#facts
  }
  say(key: string, value: Scalar | undefined): void {
    if (value !== undefined) this.#facts.set(key, value)
  }
}
export const numberOf = (text: string | undefined): number | undefined =>
  text === undefined || text === '' ? undefined : Number(text)
export const points = (units: string | undefined): number | undefined => {
  const value = numberOf(units)
  return value === undefined ? undefined : Math.round((value / 12_700) * 100) / 100
}
export function colourOf(element: PlainElement | undefined): string | undefined {
  const one = elements(element).find((its) => /^(srgbClr|schemeClr|sysClr|prstClr)$/.test(local(its.name)))
  if (one === undefined) return undefined
  const changes = elements(one).map((its) => ' ' + local(its.name) + ' ' + (attribute(its, 'val') ?? ''))
  return (attribute(one, 'val') ?? '') + changes.join('')
}
