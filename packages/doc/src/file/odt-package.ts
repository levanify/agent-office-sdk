import {
  at,
  NotAnOfficeFile,
  openDocumentFiles,
  openDocumentNames,
  openDocumentSpace,
  packOpenDocument,
  element,
  type Element,
  type OpenDocumentFiles,
  type OpenDocumentKind,
  type OpenDocumentPart,
} from '@office/ooxml'

export const odtType = 'application/vnd.oasis.opendocument.text'
export function badOdt(why: string): never {
  throw new NotAnOfficeFile('ODT: ' + why)
}
const extended = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0'
const odt = (): OpenDocumentKind => ({
  name: 'ODT',
  says: 'text document',
  type: odtType,
  spaces: {
    office: openDocumentSpace('office'),
    style: openDocumentSpace('style'),
    text: openDocumentSpace('text'),
    table: openDocumentSpace('table'),
    draw: openDocumentSpace('drawing'),
    fo: openDocumentSpace('xsl-fo-compatible'),
    svg: openDocumentSpace('svg-compatible'),
    form: openDocumentSpace('form'),
    script: openDocumentSpace('script'),
    meta: openDocumentSpace('meta'),
    xlink: 'http://www.w3.org/1999/xlink',
    dc: 'http://purl.org/dc/elements/1.1/',
  },
  named: new Set(),
  checks: ({ name, attributes }) => {
    const on = (key: string): boolean => ['true', '1'].includes(attributes[key] ?? '')
    if (on('text:protected') || on('table:protected')) badOdt('Protected sections and tables cannot be converted')
    if (
      name === 'text:hidden-text' ||
      name === 'text:hidden-paragraph' ||
      (name === 'text:section' && ['none', 'condition'].includes(attributes['text:display'] ?? '')) ||
      ['collapse', 'filter'].includes(attributes['table:visibility'] ?? '')
    )
      badOdt('Hidden content cannot be converted')
  },
})
export interface OdtParts {
  readonly content: Element
  readonly styles: Element | undefined
  readonly meta: Element | undefined
  readonly body: Element
  readonly bytes: OpenDocumentFiles['bytes']
}
export function openOdt(bytes: Uint8Array): OdtParts {
  const kind = odt(),
    files = openDocumentFiles(bytes, { ...kind, spaces: { ...kind.spaces, loext: extended } })
  const content = files.tree('content.xml', 24_000_000)
  const body = at(content, 'office:body', 'office:text')
  if (content.name !== 'office:document-content' || body === undefined) badOdt('Missing text body')
  return {
    content,
    body,
    bytes: files.bytes,
    styles: files.has('styles.xml') ? files.tree('styles.xml', 8_000_000) : undefined,
    meta: files.has('meta.xml') ? files.tree('meta.xml', 1_000_000) : undefined,
  }
}
export function packOdt(
  styles: readonly Element[],
  content: readonly Element[],
  meta: readonly Element[],
  pictures: readonly OpenDocumentPart[],
): Uint8Array | undefined {
  const names = openDocumentNames(odt().spaces)
  return packOpenDocument(
    odtType,
    [
      { path: 'content.xml', type: 'text/xml', content: element('office:document-content', names, content) },
      { path: 'styles.xml', type: 'text/xml', content: element('office:document-styles', names, styles) },
      { path: 'meta.xml', type: 'text/xml', content: element('office:document-meta', names, meta) },
      ...pictures,
    ],
    64_000_000,
  )
}
