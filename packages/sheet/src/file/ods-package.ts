import {
  at,
  childrenOf,
  element,
  elementsOf,
  NotAnOfficeFile,
  openDocumentFiles,
  openDocumentNames,
  openDocumentSpace,
  packOpenDocument,
  type Element,
  type OpenDocumentKind,
} from '@office/ooxml'

export const odsType = 'application/vnd.oasis.opendocument.spreadsheet'
export const masterPage = 'mp1'
export function badOds(why: string): never {
  throw new NotAnOfficeFile('ODS: ' + why)
}
const ods = (): OpenDocumentKind => ({
  name: 'ODS',
  says: 'spreadsheet',
  type: odsType,
  spaces: {
    office: openDocumentSpace('office'),
    table: openDocumentSpace('table'),
    text: openDocumentSpace('text'),
    manifest: openDocumentSpace('manifest'),
    of: openDocumentSpace('of', '1.2'),
    style: openDocumentSpace('style'),
    number: openDocumentSpace('datastyle'),
    fo: openDocumentSpace('xsl-fo-compatible'),
  },
  named: new Set(['table:formula']),
  checks: ({ attributes }) => {
    const on = (name: string): boolean => ['true', '1'].includes(attributes[name] ?? '')
    if (on('table:protected') || on('table:structure-protected')) badOds('A protected table cannot be converted')
  },
})
interface OdsDocument {
  readonly body: Element
  readonly styles: readonly Element[]
}
export function odsDocument(bytes: Uint8Array): OdsDocument {
  const files = openDocumentFiles(bytes, ods())
  const shared = files.has('styles.xml') ? files.tree('styles.xml', 8_000_000) : undefined
  const document = files.tree('content.xml', 24_000_000)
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
  const names = openDocumentNames(ods().spaces)
  const content = element('office:document-content', names, [
    element('office:automatic-styles', {}, styles),
    element('office:body', {}, [element('office:spreadsheet', {}, tables)]),
  ])
  const pages = styles.some((style) => style.attributes['style:master-page-name'] === masterPage)
    ? [
        element('office:automatic-styles', {}, [element('style:page-layout', { 'style:name': 'pm1' })]),
        element('office:master-styles', {}, [
          element('style:master-page', { 'style:name': masterPage, 'style:page-layout-name': 'pm1' }),
        ]),
      ]
    : []
  const shared = element('office:document-styles', names, [element('office:styles'), ...pages])
  return packOpenDocument(
    odsType,
    [
      { path: 'content.xml', type: 'text/xml', content },
      { path: 'styles.xml', type: 'text/xml', content: shared },
    ],
    24_000_000,
  )
}
