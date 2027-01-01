import { childrenOf, element, type Element } from '../xml/element.ts'
import { notOffice } from '../xml/damage.ts'
import { bytesOfText, packFiles, strictUtf8 } from '../xml/encoding.ts'
import { readXml } from '../xml/read.ts'
import { writeXml } from '../xml/write.ts'
import { OfficePackage } from './office-package.ts'

export const openDocumentSpace = (name: string, version = '1.0'): string =>
  `urn:oasis:names:tc:opendocument:xmlns:${name}:${version}`
const manifestSpace = 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0'
const manifestPath = 'META-INF/manifest.xml'

export interface OpenDocumentKind {
  readonly name: 'ODS' | 'ODT'
  readonly says: string
  readonly type: string
  readonly spaces: Readonly<Record<string, string>>
  readonly named: ReadonlySet<string>
  readonly checks: (element: Element) => void
}
export interface OpenDocumentFiles {
  readonly tree: (path: string, limit: number) => Element
  readonly has: (path: string) => boolean
  readonly bytes: (path: string) => Uint8Array | undefined
}

export function openDocumentFiles(bytes: Uint8Array, kind: OpenDocumentKind): OpenDocumentFiles {
  const bad = (why: string): never => notOffice(`${kind.name}: ${why}`)
  const files = OfficePackage.entries(bytes)
  const aliases = new Map(Object.entries({ ...kind.spaces, manifest: manifestSpace }).map(([name, uri]) => [uri, name]))
  const qualified = (tree: Element, inherited: ReadonlyMap<string, string>, depth: number): Element => {
    if (depth > 128) return bad('Too many nested elements')
    let changes: Map<string, string> | undefined
    for (const [key, uri] of Object.entries(tree.attributes)) {
      if (key !== 'xmlns' && !key.startsWith('xmlns:')) continue
      changes ??= new Map(inherited)
      changes.set(key.slice(6), aliases.get(uri) ?? 'unknown')
      if (changes.size > 128) return bad('Too many namespaces')
    }
    const scope = changes ?? inherited
    const nameOf = (word: string): string => {
      const index = word.indexOf(':')
      return (scope.get(index < 0 ? '' : word.slice(0, index)) ?? 'unknown') + ':' + word.slice(index + 1)
    }
    const attributes = new Map<string, string>()
    for (const [key, value] of Object.entries(tree.attributes)) {
      if (key === 'xmlns' || key.startsWith('xmlns:')) continue
      const name = key.includes(':') ? nameOf(key) : key
      if (name.startsWith('unknown:')) continue
      if (attributes.has(name)) return bad('Conflicting attributes')
      attributes.set(name, kind.named.has(name) ? nameOf(value) : value)
    }
    const own = { name: nameOf(tree.name), attributes: Object.fromEntries(attributes) }
    if (own.name === 'manifest:encryption-data') return bad('Encrypted files cannot be imported')
    kind.checks({ ...own, children: [] })
    return {
      ...own,
      children: tree.children.map((c) => (typeof c === 'string' ? c : qualified(c, scope, depth + 1))),
    }
  }
  const read = (path: string, limit: number): string => {
    const part = files.get(path)
    if (part === undefined || part.length > limit) return bad('Missing or excessive ' + path)
    return strictUtf8(part) ?? bad('Invalid UTF-8 in ' + path)
  }
  const tree = (path: string, limit: number): Element =>
    qualified(readXml(read(path, limit)), new Map([['xml', 'xml']]), 0)
  if (read('mimetype', 128) !== kind.type) return bad(`The file is not an OpenDocument ${kind.says}`)
  if ([...files.keys()].some((path) => /^META-INF\/.*signatures\.xml$/i.test(path)))
    return bad('Signed files cannot be converted')
  const manifest = tree(manifestPath, 2_000_000)
  const lists = (path: string, type: string): boolean =>
    childrenOf(manifest, 'manifest:file-entry').some(
      (e) => e.attributes['manifest:full-path'] === path && e.attributes['manifest:media-type'] === type,
    )
  if (manifest.name !== 'manifest:manifest' || !lists('/', kind.type) || !lists('content.xml', 'text/xml'))
    return bad(`Invalid ${kind.says} manifest`)
  return { tree, has: (path) => files.has(path), bytes: (path) => files.get(path) }
}

export interface OpenDocumentPart {
  readonly path: string
  readonly type: string
  readonly content: Element | Uint8Array
}
export const openDocumentNames = (spaces: OpenDocumentKind['spaces']): Readonly<Record<string, string>> => ({
  ...Object.fromEntries(Object.entries(spaces).map(([prefix, uri]) => ['xmlns:' + prefix, uri])),
  'office:version': '1.3',
})
export function packOpenDocument(
  type: string,
  parts: readonly OpenDocumentPart[],
  limit: number,
): Uint8Array | undefined {
  const entry = (path: string, kind: string): Element =>
    element('manifest:file-entry', { 'manifest:full-path': path, 'manifest:media-type': kind })
  const manifest = element('manifest:manifest', { 'xmlns:manifest': manifestSpace, 'manifest:version': '1.3' }, [
    entry('/', type),
    ...parts.map((part) => entry(part.path, part.type)),
  ])
  const files = parts.map(({ path, content }) => ({
    path,
    bytes: content instanceof Uint8Array ? content : bytesOfText(writeXml(content)),
    squeeze: !(content instanceof Uint8Array),
  }))
  if (files.reduce((sum, { bytes }) => sum + bytes.length, 0) > limit) return undefined
  return packFiles([
    { path: 'mimetype', bytes: bytesOfText(type), squeeze: false },
    { path: manifestPath, bytes: bytesOfText(writeXml(manifest)), squeeze: true },
    ...files,
  ])
}
