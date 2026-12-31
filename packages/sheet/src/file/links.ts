import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import { attribute, childrenOf, element, writeXml, type Element, type Relation } from '@office/ooxml'
import { CellLink, type SheetParts } from '../model/sheet-parts.ts'
import { areaIn, refOf, type View } from './places.ts'
import { readEscaped, writeEscaped } from './escaped-text.ts'
import { given, type SheetSource } from './sheet-source.ts'
const readCellLink = Schema.decodeUnknownSync(CellLink)

export const keptXml = (e: Element): KeptXml => Schema.decodeUnknownSync(KeptXml)(writeXml(e, false))
export const readMerges = (source: SheetSource): SheetParts['merges'] =>
  childrenOf(source.one('mergeCells'), 'mergeCell').flatMap((m) => areaIn(attribute(m, 'ref')) ?? [])
export function writeMerges({ sheet }: View): readonly Element[] {
  const refs = [...new Set(sheet.parts.merges.flatMap((a) => refOf(sheet, a) ?? []))].filter((r) => r.includes(':'))
  return refs.length === 0
    ? []
    : [
        element(
          'mergeCells',
          { count: refs.length },
          refs.map((ref) => element('mergeCell', { ref })),
        ),
      ]
}

export function readLinks(source: SheetSource, relations: readonly Relation[]): SheetParts['links'] {
  return childrenOf(source.one('hyperlinks'), 'hyperlink').flatMap((h) => {
    const area = areaIn(attribute(h, 'ref')),
      to = relations.find((r) => r.id === attribute(h, 'r:id')),
      place = attribute(h, 'location'),
      tip = attribute(h, 'tooltip')
    if (area === undefined || (to === undefined && place === undefined)) return []
    return [
      readCellLink({
        area,
        to: to === undefined ? place : place === undefined ? to.target : `${to.target}#${place}`,
        inside: to === undefined,
        ...given('tip', tip === undefined ? undefined : readEscaped(tip)),
      }),
    ]
  })
}
export const linksMeaning = ({ sheet }: View): unknown =>
  sheet.parts.links.map((l) => ({ ...l, area: refOf(sheet, l.area) }))
export function writeLinks({ sheet }: View, relate: (target: string) => string): readonly Element[] {
  const links = sheet.parts.links.flatMap((l) => {
    const ref = refOf(sheet, l.area),
      mark = l.to.indexOf('#')
    if (ref === undefined || l.to === '') return []
    const target = mark > 0 ? l.to.slice(0, mark) : l.to,
      place = l.inside ? l.to.replace(/^#/, '') : mark > 0 ? l.to.slice(mark + 1) : undefined
    return [
      element('hyperlink', {
        ref,
        'r:id': l.inside ? undefined : relate(target),
        location: place,
        tooltip: l.tip === undefined ? undefined : writeEscaped(l.tip),
      }),
    ]
  })
  return links.length === 0 ? [] : [element('hyperlinks', {}, links)]
}
