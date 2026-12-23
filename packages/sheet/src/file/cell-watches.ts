import { attribute, element, elementsOf, type Element } from '@office/ooxml'
import type { Area } from '../model/cell.ts'
import { maximumWatches } from '../model/watched.ts'
import type { SheetSource } from './sheet-source.ts'
import { areaIn, refOf, type View } from './places.ts'
export function readCellWatches(source: SheetSource): {
  readonly watches?: readonly Area[]
  readonly foreignWatches?: true
} {
  const all = source.all('cellWatches'),
    [group] = all
  if (group === undefined) return {}
  const foreign = { foreignWatches: true } as const
  if (all.length !== 1 || Object.keys(group.attributes).length > 0) return foreign
  const watches: Area[] = [],
    seen = new Set<string>()
  for (const node of elementsOf(group)) {
    const address = attribute(node, 'r')
    if (
      node.name !== 'cellWatch' ||
      address === undefined ||
      Object.keys(node.attributes).length !== 1 ||
      node.children.length > 0 ||
      !/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(address) ||
      seen.has(address) ||
      watches.length >= maximumWatches
    )
      return foreign
    const at = areaIn(address)
    if (at === undefined) return foreign
    seen.add(address)
    watches.push(at)
  }
  return watches.length === 0 ? foreign : { watches }
}
export function writeCellWatches({ sheet }: View): readonly Element[] {
  const cells = (sheet.parts.view.watches ?? []).flatMap((area) => {
    const r = refOf(sheet, area)
    return r === undefined ? [] : [element('cellWatch', { r })]
  })
  return cells.length === 0 ? [] : [element('cellWatches', {}, cells)]
}
