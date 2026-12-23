import { element, type Element, type OpenDocumentPart } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { OdtBlockWriter } from './odt-written-blocks.ts'
import { pt } from './odt-written-looks.ts'
import { OdtAutomaticStyles, OdtNamedStyles } from './odt-written-styles.ts'
import { packOdt } from './odt-package.ts'
import type { StoryBlock, StoryEdge, StoryPage, StoryPicture, WrittenStory } from './story-parts.ts'

const endings: ReadonlyMap<string, string> = new Map([
  ['image/png', 'png'],
  ['image/jpeg', 'jpg'],
  ['image/gif', 'gif'],
])
function pageLayout(page: StoryPage, hasHeader: boolean, hasFooter: boolean): Element {
  const above = hasHeader && page.header < page.top,
    below = hasFooter && page.footer < page.bottom
  const furniture = (name: string, has: boolean, height: number): Element =>
    element(
      name,
      {},
      has
        ? [element('style:header-footer-properties', { 'fo:min-height': pt(height), 'fo:margin-bottom': '0pt' })]
        : [],
    )
  return element('style:page-layout', { 'style:name': 'PageLayout' }, [
    element('style:page-layout-properties', {
      'fo:page-width': pt(page.width),
      'fo:page-height': pt(page.height),
      'style:print-orientation': page.width > page.height ? 'landscape' : 'portrait',
      'fo:margin-top': pt(above ? page.header : page.top),
      'fo:margin-right': pt(page.right),
      'fo:margin-bottom': pt(below ? page.footer : page.bottom),
      'fo:margin-left': pt(page.left),
    }),
    furniture('style:header-style', above, page.top - page.header),
    furniture('style:footer-style', below, page.bottom - page.footer),
  ])
}
const isEmpty = ({ usual, first = [], even = [] }: StoryEdge): boolean =>
  usual.length + first.length + even.length === 0
export function writeOdt(
  doc: DocReader,
  { page, blocks, header, footer }: WrittenStory,
  note: (text: string) => void,
): Uint8Array | undefined {
  const { formatting } = doc,
    pictures = new Map<string, OpenDocumentPart>(),
    named = new OdtNamedStyles(formatting)
  named.use(formatting.sheet.standard('paragraph')?.id)
  const picture = ({ path, type, bytes }: StoryPicture): string => {
    const known = pictures.get(path)
    if (known !== undefined) return known.path
    const made = { path: `Pictures/picture${pictures.size + 1}.${endings.get(type) ?? 'bin'}`, type, content: bytes }
    pictures.set(path, made)
    return made.path
  }
  const part = (prefix: string) => {
    const automatic = new OdtAutomaticStyles(prefix),
      writer = new OdtBlockWriter({ formatting, named, automatic, prefix, note, picture })
    return { automatic, writer }
  }
  const body = part(''),
    written = body.writer.write(blocks),
    furniture = part('M'),
    variant = (name: string, content: readonly StoryBlock[] | undefined): readonly Element[] =>
      content === undefined
        ? []
        : [element(name, {}, content.length === 0 ? [element('text:p')] : furniture.writer.write(content))],
    region = (name: string, edge: StoryEdge): readonly Element[] =>
      isEmpty(edge)
        ? []
        : [
            ...variant(name, edge.usual),
            ...variant(`${name}-left`, edge.even),
            ...variant(`${name}-first`, edge.first),
          ],
    regions = [...region('style:header', header), ...region('style:footer', footer)]
  return packOdt(
    [
      element('office:styles', {}, named.elements),
      element('office:automatic-styles', {}, [
        ...furniture.automatic.elements,
        ...furniture.writer.lists.styles,
        pageLayout(page, !isEmpty(header), !isEmpty(footer)),
      ]),
      element('office:master-styles', {}, [
        element('style:master-page', { 'style:name': 'Standard', 'style:page-layout-name': 'PageLayout' }, regions),
      ]),
    ],
    [
      element('office:automatic-styles', {}, [...body.automatic.elements, ...body.writer.lists.styles]),
      element('office:body', {}, [element('office:text', {}, written)]),
    ],
    [element('office:meta', {}, [element('dc:title', {}, [doc.title])])],
    [...pictures.values()],
  )
}
