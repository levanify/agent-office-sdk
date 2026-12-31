import { Result } from 'effect'
import { strFromU8, strToU8 } from 'fflate'
import { attemptOr } from '../xml/attempt.ts'
import { NotAnOfficeFile, notOffice } from '../xml/damage.ts'
import { element, elementsOf, type Element } from '../xml/element.ts'
import { readXml } from '../xml/read.ts'
import { writeXml } from '../xml/write.ts'
import { unzipped, zipped } from './fast-zip.ts'

export interface Relation {
  readonly id: string
  readonly type: string
  readonly target: string
  readonly external: boolean
}

const limits = { unpacked: 500_000_000, files: 20_000 } as const
export const partName = (name: string): string => name.replaceAll('\\', '/').replace(/^\/+/, '')
export const leadsOut = (path: string): boolean =>
  path.split('/').includes('..') || path === '__proto__' || path.includes('\u0000')
const folderOf = (path: string): string => path.slice(0, path.lastIndexOf('/') + 1)
export const relationsPath = (path: string): string =>
  `${folderOf(path)}_rels/${path.slice(path.lastIndexOf('/') + 1)}.rels`
export function resolvePath(from: string, target: string): string {
  const parts = target.startsWith('/')
    ? []
    : folderOf(from)
        .split('/')
        .filter((p) => p !== '')
  for (const part of target.split('/')) {
    if (part === '..') parts.pop()
    else if (part !== '.' && part !== '') parts.push(part)
  }
  return parts.join('/')
}
export function relativePath(from: string, to: string): string {
  const here = folderOf(from)
      .split('/')
      .filter((p) => p !== ''),
    there = to.split('/')
  let same = 0
  while (same < here.length && here[same] === there[same] && same < there.length - 1) same++
  return [...here.slice(same).map(() => '..'), ...there.slice(same)].join('/')
}

function wide(bytes: Uint8Array): string {
  const parts: string[] = []
  for (let i = 2; i + 1 < bytes.length; i += 2)
    parts.push(String.fromCharCode((bytes[i] ?? 0) | ((bytes[i + 1] ?? 0) << 8)))
  return parts.join('')
}

const relationsType = 'application/vnd.openxmlformats-package.relationships+xml',
  typesPath = '[Content_Types].xml',
  typesSpace = 'http://schemas.openxmlformats.org/package/2006/content-types',
  bare = (name: string): string => name.slice(name.indexOf(':') + 1)
export const readTypes = (text: string): Element => {
  const types = readXml(text)
  return types.name.includes(':')
    ? {
        ...types,
        name: bare(types.name),
        attributes: { xmlns: typesSpace },
        children: types.children.map((t) => (typeof t === 'string' ? t : { ...t, name: bare(t.name) })),
      }
    : types
}

interface TypesListed {
  readonly own: ReadonlyMap<string, string | undefined>
  readonly usual: ReadonlyMap<string, string | undefined>
}
function typesListed(types: Element): TypesListed {
  const all = elementsOf(types).toReversed(),
    listed = (name: string, key: string) =>
      new Map(
        all
          .filter((t) => t.name === name)
          .map((t) => [(t.attributes[key] ?? '').toLowerCase(), t.attributes['ContentType']] as const),
      )
  return { own: listed('Override', 'PartName'), usual: listed('Default', 'Extension') }
}
function entriesFrom(bytes: Uint8Array): Result.Result<ReadonlyMap<string, Uint8Array>, NotAnOfficeFile> {
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b)
    return Result.fail(
      new NotAnOfficeFile({
        message:
          bytes[0] === 0xd0
            ? 'This is an old or a locked Office file. Save it as a current one without a password'
            : 'This is not an Office file',
      }),
    )
  const names = new Set<string>()
  let size = 0,
    count = 0
  const files = attemptOr(
    () => {
      unzipped(bytes, (file) => {
        size += file.originalSize
        count++
        if (size > limits.unpacked || count > limits.files) notOffice('This file is too large when it is unpacked')
        const name = partName(file.name).toLowerCase()
        if (names.has(name)) notOffice(`This file is damaged. It has two parts with the name ${partName(file.name)}`)
        names.add(name)
        return false
      })
      return unzipped(bytes, (file) => !file.name.endsWith('/'))
    },
    (cause) =>
      cause instanceof NotAnOfficeFile
        ? cause
        : new NotAnOfficeFile({ message: 'This file is damaged and cannot be unpacked', cause }),
  )
  return Result.map(
    files,
    (all) =>
      new Map(
        [...all].flatMap(([name, data]) => {
          const path = partName(name)
          return leadsOut(path) ? [] : [[path, data]]
        }),
      ),
  )
}
export class OfficePackage {
  #listed: (TypesListed & { readonly of: Element }) | undefined
  readonly #parts: Map<string, Uint8Array>
  readonly #trees = new Map<string, Element>()
  constructor(parts: ReadonlyMap<string, Uint8Array>) {
    this.#parts = new Map(parts)
  }

  static entries(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
    return Result.getOrThrow(entriesFrom(bytes))
  }
  static from(bytes: Uint8Array): Result.Result<OfficePackage, NotAnOfficeFile> {
    const parts = entriesFrom(bytes)
    if (Result.isFailure(parts)) return Result.fail(parts.failure)
    return parts.success.has(typesPath)
      ? Result.succeed(new OfficePackage(parts.success))
      : Result.fail(new NotAnOfficeFile({ message: 'This is not an Office file' }))
  }
  static open(bytes: Uint8Array): OfficePackage {
    return Result.getOrThrow(OfficePackage.from(bytes))
  }
  get paths(): readonly string[] {
    return [...this.#parts.keys()]
  }
  has(path: string): boolean {
    return this.#parts.has(path)
  }
  bytes(path: string): Uint8Array | undefined {
    return this.#parts.get(path)
  }
  text(path: string): string | undefined {
    const bytes = this.#parts.get(path)
    if (bytes === undefined) return undefined
    if (bytes[0] === 0xff && bytes[1] === 0xfe) return wide(bytes)
    return strFromU8(bytes)
  }
  xml(path: string): Element | undefined {
    const known = this.#trees.get(path)
    if (known !== undefined) return known
    const text = this.text(path)
    if (text === undefined) return undefined
    const tree = path === typesPath ? readTypes(text) : readXml(text)
    this.#trees.set(path, tree)
    return tree
  }
  relations(path: string): readonly Relation[] {
    const tree = this.xml(relationsPath(path))
    return tree === undefined
      ? []
      : elementsOf(tree).map((r) => {
          const external = r.attributes['TargetMode'] === 'External',
            target = r.attributes['Target'] ?? ''
          return {
            id: r.attributes['Id'] ?? '',
            type: r.attributes['Type'] ?? '',
            target: external ? target : resolvePath(path, target),
            external,
          }
        })
  }
  contentType(path: string): string | undefined {
    const types = this.xml(typesPath)
    if (types === undefined) return undefined
    if (this.#listed?.of !== types) this.#listed = { of: types, ...typesListed(types) }
    const ending = path.slice(path.lastIndexOf('.') + 1).toLowerCase()
    return this.#listed.own.get(`/${path}`.toLowerCase()) ?? this.#listed.usual.get(ending)
  }

  setBytes(path: string, bytes: Uint8Array, contentType?: string): void {
    this.#parts.set(path, bytes)
    this.#trees.delete(path)
    if (contentType !== undefined) this.#declare(path, contentType)
  }
  setXml(path: string, tree: Element, contentType?: string): void {
    this.#parts.set(path, strToU8(writeXml(tree)))
    this.#trees.set(path, tree)
    if (contentType !== undefined) this.#declare(path, contentType)
  }
  remove(path: string): void {
    this.#drop(relationsPath(path))
    this.#drop(path)
  }
  #drop(path: string): void {
    this.#parts.delete(path)
    this.#trees.delete(path)
    const types = this.xml(typesPath),
      said = types?.children.filter((t) => typeof t === 'string' || t.attributes['PartName'] !== `/${path}`)
    if (types !== undefined && said !== undefined && said.length < types.children.length)
      this.setXml(typesPath, { ...types, children: said })
  }
  setRelations(path: string, relations: readonly Relation[]): void {
    const own = relationsPath(path)
    if (relations.length === 0) {
      this.#drop(own)
      return
    }
    this.setXml(
      own,
      element(
        'Relationships',
        { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' },
        relations.map((r) =>
          element('Relationship', {
            Id: r.id,
            Type: r.type,
            Target: r.external ? r.target : path === '' ? r.target : relativePath(path, r.target),
            TargetMode: r.external ? 'External' : undefined,
          }),
        ),
      ),
      this.contentType(own) === undefined ? relationsType : undefined,
    )
  }
  relate(path: string, type: string, target: string, external = false): string {
    const now = this.relations(path),
      same = now.find((r) => r.type === type && r.target === target && r.external === external)
    if (same !== undefined) return same.id
    const used = new Set(now.map((r) => r.id))
    let n = now.length + 1
    while (used.has(`rId${n}`)) n++
    this.setRelations(path, [...now, { id: `rId${n}`, type, target, external }])
    return `rId${n}`
  }
  freePath(pattern: string): string {
    const taken = new Set([...this.#parts.keys()].map((path) => path.toLowerCase()))
    let n = 1
    while (taken.has(pattern.replace('#', String(n)).toLowerCase())) n++
    return pattern.replace('#', String(n))
  }
  copy(): OfficePackage {
    return new OfficePackage(this.#parts)
  }
  save(level: 0 | 1 | 6 = 6): Uint8Array {
    const first = [typesPath, '_rels/.rels'],
      order = [...first.filter((p) => this.#parts.has(p)), ...[...this.#parts.keys()].filter((p) => !first.includes(p))]
    return zipped(
      order.flatMap((path) => {
        const bytes = this.#parts.get(path)
        return bytes === undefined ? [] : [{ path, bytes, level }]
      }),
    )
  }
  #declare(path: string, contentType: string): void {
    if (this.contentType(path) === contentType) return
    const types = this.xml(typesPath) ?? element('Types', { xmlns: typesSpace })
    this.setXml(typesPath, {
      ...types,
      children: [
        ...types.children.filter((t) => typeof t === 'string' || t.attributes['PartName'] !== `/${path}`),
        element('Override', { PartName: `/${path}`, ContentType: contentType }),
      ],
    })
  }
}
