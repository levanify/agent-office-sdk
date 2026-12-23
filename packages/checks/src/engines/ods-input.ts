import { bytesOfText, packFiles } from '@office/ooxml'

const type = 'application/vnd.oasis.opendocument.spreadsheet',
  base = 'urn:oasis:names:tc:opendocument:xmlns:',
  spaces = [
    `xmlns:office="${base}office:1.0"`,
    `xmlns:table="${base}table:1.0"`,
    `xmlns:text="${base}text:1.0"`,
    `xmlns:style="${base}style:1.0"`,
    `xmlns:number="${base}datastyle:1.0"`,
    `xmlns:fo="${base}xsl-fo-compatible:1.0"`,
    `xmlns:of="${base}of:1.2"`,
  ].join(' ')
interface Content {
  readonly tables: string
  readonly automatic?: string
  readonly shared?: string
}
export function odsInput({ tables, automatic = '', shared }: Content): Uint8Array {
  const part = (path: string, xml: string) => ({ path, bytes: bytesOfText(xml), squeeze: true }),
    entry = (path: string, media: string) => `<m:file-entry m:full-path="${path}" m:media-type="${media}"/>`
  return packFiles([
    { path: 'mimetype', bytes: bytesOfText(type), squeeze: false },
    part(
      'content.xml',
      `<office:document-content ${spaces}><office:automatic-styles>${automatic}</office:automatic-styles><office:body><office:spreadsheet>${tables}</office:spreadsheet></office:body></office:document-content>`,
    ),
    part(
      'META-INF/manifest.xml',
      `<m:manifest xmlns:m="${base}manifest:1.0">${entry('/', type)}${entry('content.xml', 'text/xml')}${shared === undefined ? '' : entry('styles.xml', 'text/xml')}</m:manifest>`,
    ),
    ...(shared === undefined
      ? []
      : [
          part(
            'styles.xml',
            `<office:document-styles ${spaces}><office:styles>${shared}</office:styles></office:document-styles>`,
          ),
        ]),
  ])
}
