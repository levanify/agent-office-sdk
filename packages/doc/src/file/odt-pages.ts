import { at, child, childrenOf, element, type Element } from '@office/ooxml'
import type { EdgeKind, EdgePages } from '../model/section-changes.ts'
import { put, setting, twips } from '../model/tree.ts'
import { length } from './odt-looks.ts'

const usual = { width: 595.3, height: 841.9, edge: 56.7 } as const
export interface OdtRegion {
  readonly kind: EdgeKind
  readonly pages: EdgePages
  readonly source: Element
}
export interface OdtPage {
  readonly section: Element
  readonly room: number
  readonly master: string | undefined
  readonly hasEven: boolean
  readonly regions: readonly OdtRegion[]
}
interface Masters {
  readonly usual: Element | undefined
  readonly opening: Element | undefined
}
const nameOf = (master: Element | undefined): string | undefined => master?.attributes['style:name']
const layoutName = (master: Element | undefined): string | undefined => master?.attributes['style:page-layout-name']
function mastersOf(styles: Element | undefined, named: string | undefined, note: (text: string) => void): Masters {
  const all = childrenOf(child(styles, 'office:master-styles'), 'style:master-page'),
    of = (name: string | undefined): Element | undefined => all.find((e) => nameOf(e) === name),
    first = of(named) ?? of('Standard') ?? all[0],
    next = of(first?.attributes['style:next-style-name'])
  if (next === undefined || next === first) return { usual: first, opening: undefined }
  if ((of(next.attributes['style:next-style-name']) ?? next) !== next) {
    note('Alternating page styles use the first page layout.')
    return { usual: first, opening: undefined }
  }
  if (layoutName(first) !== layoutName(next)) note('The first page uses the page layout of the pages after it.')
  return { usual: next, opening: first }
}
const regionIn = (master: Element | undefined, kind: EdgeKind, which = ''): Element | undefined => {
  const found = child(master, `style:${kind}${which}`) ?? child(master, `loext:${kind}${which}`)
  return found?.attributes['style:display'] === 'false' ? undefined : found
}
export function odtPage(styles: Element | undefined, named: string | undefined, note: (text: string) => void): OdtPage {
  const { usual: master, opening } = mastersOf(styles, named, note)
  const layout = childrenOf(child(styles, 'office:automatic-styles'), 'style:page-layout').find(
      (e) => e.attributes['style:name'] === layoutName(master),
    ),
    look = child(layout, 'style:page-layout-properties')?.attributes ?? {}
  const size = (name: string, own: number): number => {
    const said = length(look[name])
    return said === undefined || said < 36 ? own : said
  }
  const edge = (side: string): number =>
    Math.max(0, length(look[`fo:margin-${side}`] ?? look['fo:margin']) ?? usual.edge)
  const furniture = (kind: EdgeKind, gap: 'bottom' | 'top'): number => {
    const own = at(layout, `style:${kind}-style`, 'style:header-footer-properties')?.attributes ?? {}
    return child(master, `style:${kind}`) === undefined
      ? 0
      : (length(own['svg:height'] ?? own['fo:min-height']) ?? 0) + (length(own[`fo:margin-${gap}`]) ?? 0)
  }
  const width = size('fo:page-width', usual.width),
    height = size('fo:page-height', usual.height),
    left = edge('left'),
    right = edge('right'),
    top = edge('top'),
    bottom = edge('bottom')
  const variants = (['header', 'footer'] as const).map((kind) => {
    const always = regionIn(master, kind)
    return {
      kind,
      always,
      first:
        opening === undefined
          ? always && regionIn(master, kind, '-first')
          : (regionIn(opening, kind, '-first') ?? regionIn(opening, kind)),
      even: always && regionIn(master, kind, '-left'),
    }
  })
  const hasFirst = opening !== undefined || variants.some(({ first }) => first !== undefined),
    hasEven = variants.some(({ even }) => even !== undefined)
  const regions = variants.flatMap(({ kind, always, first, even }) => {
    const seats: readonly (readonly [EdgePages, Element | undefined])[] = [
      ['default', always],
      ['first', hasFirst ? (first ?? (opening === undefined ? always : undefined)) : undefined],
      ['even', hasEven ? (even ?? always) : undefined],
    ]
    return seats.flatMap(([pages, source]) => (source === undefined ? [] : [{ kind, pages, source }]))
  })
  const section = element('w:sectPr', {}, [
    element('w:pgSz', {
      'w:w': twips(width),
      'w:h': twips(height),
      'w:orient': width > height ? 'landscape' : undefined,
    }),
    element('w:pgMar', {
      'w:top': twips(top + furniture('header', 'bottom')),
      'w:right': twips(right),
      'w:bottom': twips(bottom + furniture('footer', 'top')),
      'w:left': twips(left),
      'w:header': twips(top),
      'w:footer': twips(bottom),
      'w:gutter': 0,
    }),
    element('w:cols', { 'w:space': 720 }),
  ])
  return {
    section: hasFirst ? put(section, setting('w:titlePg', true)) : section,
    room: Math.max(36, width - left - right),
    master: nameOf(master),
    hasEven,
    regions,
  }
}
