import {
  at,
  bytesOfText,
  childrenOf,
  element,
  elementsOf,
  NotAnOfficeFile,
  OfficePackage,
  packFiles,
  readXml,
  strictUtf8,
  writeXml,
  type Element,
} from '@office/ooxml'

export const odsType = 'application/vnd.oasis.opendocument.spreadsheet'
const base = 'urn:oasis:names:tc:opendocument:xmlns:'
const spaces = {
  office: base + 'office:1.0',
  table: base + 'table:1.0',
  text: base + 'text:1.0',
  manifest: base + 'manifest:1.0',
  of: base + 'of:1.2',
  style: base + 'style:1.0',
  number: base + 'datastyle:1.0',
  fo: base + 'xsl-fo-compatible:1.0',
} as const
const aliases: ReadonlyMap<string, string> = new Map(Object.entries(spaces).map(([prefix, uri]) => [uri, prefix]))
export function badOds(why: string): never {
  throw new NotAnOfficeFile('ODS: ' + why)
}

function qualified(tree: Element, inherited: ReadonlyMap<string, string>, depth = 0): Element {
  if (depth > 128) badOds('Too many nested elements')
  let changes: Map<string, string> | undefined
  for (const [key, uri] of Object.entries(tree.attributes)) {
    if (key !== 'xmlns' && !key.startsWith('xmlns:')) continue
    changes ??= new Map(inherited)
    changes.set(key.slice(6), aliases.get(uri) ?? 'unknown')
    if (changes.size > 128) badOds('Too many namespaces')
  }
  const scope = changes ?? inherited
  const nameOf = (word: string, attribute = false): string => {
    const index = word.indexOf(':')
    if (index < 0 && attribute) return word
    const source = index < 0 ? '' : word.slice(0, index)
    return (scope.get(source) ?? 'unknown') + ':' + word.slice(index + 1)
  }
  const attributes = new Map<string, string>()
  for (const [key, value] of Object.entries(tree.attributes)) {
    if (key === 'xmlns' || key.startsWith('xmlns:')) continue
    const name = nameOf(key, true)
    if (name.startsWith('unknown:')) continue
    if (attributes.has(name)) badOds('Conflicting attributes')
    attributes.set(name, name === 'table:formula' ? nameOf(value) : value)
  }
  const name = nameOf(tree.name)
  if (name === 'manifest:encryption-data') badOds('Encrypted files cannot be imported')
  if (
    ['true', '1'].includes(attributes.get('table:protected') ?? '') ||
    ['true', '1'].includes(attributes.get('table:structure-protected') ?? '')
  )
    badOds('A protected table cannot be converted')
  if (
    attributes.get('table:visibility') === 'collapse' ||
    attributes.get('table:visibility') === 'filter' ||
    attributes.get('table:display') === 'false' ||
    attributes.get('table:display') === '0'
  )
    badOds('Hidden data cannot be converted')
  return {
    name,
    attributes: Object.fromEntries(attributes),
    children: tree.children.map((c) => (typeof c === 'string' ? c : qualified(c, scope, depth + 1))),
  }
}
interface OdsDocument {
  readonly body: Element
  readonly styles: readonly Element[]
}
export function odsDocument(bytes: Uint8Array): OdsDocument {
  const files = OfficePackage.entries(bytes)
  const read = (file: string, limit: number) => {
    const part = files.get(file)
    if (part === undefined || part.length > limit) badOds('Missing or excessive ' + file)
    return strictUtf8(part) ?? badOds('Invalid UTF-8 in ' + file)
  }
  if (read('mimetype', 128) !== odsType) badOds('The file is not an OpenDocument spreadsheet')
  if ([...files.keys()].some((path) => /^META-INF\/.*signatures\.xml$/i.test(path)))
    badOds('Signed files cannot be converted')
  const xml = (name: string, limit: number) => qualified(readXml(read(name, limit)), new Map())
  const manifest = xml('META-INF/manifest.xml', 2_000_000)
  const has = (path: string, type: string) =>
    childrenOf(manifest, 'manifest:file-entry').some(
      (e) => e.attributes['manifest:full-path'] === path && e.attributes['manifest:media-type'] === type,
    )
  if (manifest.name !== 'manifest:manifest' || !has('/', odsType) || !has('content.xml', 'text/xml'))
    badOds('Invalid spreadsheet manifest')
  const shared = files.has('styles.xml') ? xml('styles.xml', 8_000_000) : undefined
  const document = xml('content.xml', 24_000_000)
  const body = at(document, 'office:body', 'office:spreadsheet')
  if (document.name !== 'office:document-content' || body === undefined || elementsOf(body).length === 0)
    badOds('Missing spreadsheet body')
  const styles = [shared, document].flatMap((tree) => [
    ...childrenOf(tree, 'office:styles'),
    ...childrenOf(tree, 'office:automatic-styles'),
  ])
  return { body, styles }
}
export function odsPackage(tables: readonly Element[], styles: readonly Element[]): Uint8Array | undefined {
  const namespaces = Object.fromEntries(Object.entries(spaces).map(([prefix, uri]) => ['xmlns:' + prefix, uri]))
  const content = element('office:document-content', { ...namespaces, 'office:version': '1.3' }, [
    element('office:automatic-styles', {}, styles),
    element('office:body', {}, [element('office:spreadsheet', {}, tables)]),
  ])
  const entry = (path: string, type: string) =>
    element('manifest:file-entry', { 'manifest:full-path': path, 'manifest:media-type': type })
  const manifest = element('manifest:manifest', { 'xmlns:manifest': spaces.manifest, 'manifest:version': '1.3' }, [
    entry('/', odsType),
    entry('content.xml', 'text/xml'),
  ])
  const bytes = bytesOfText(writeXml(content))
  if (bytes.length > 24_000_000) return undefined
  return packFiles([
    { path: 'mimetype', bytes: bytesOfText(odsType), squeeze: false },
    { path: 'META-INF/manifest.xml', bytes: bytesOfText(writeXml(manifest)), squeeze: true },
    { path: 'content.xml', bytes, squeeze: true },
  ])
}
