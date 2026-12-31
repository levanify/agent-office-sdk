import { attribute, everyElement, readXml, relationsPath, resolvePath, textOfBytes, type Element } from '@office/ooxml'
import { boxIn } from '../model/boxes.ts'
import type { Pivot } from '../model/pivot-parts.ts'
import { readSpot, type Box } from '../model/address.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

function tree(book: WorkbookReader, path: string): Element | undefined {
  const bytes = book.keptPart(path)
  return bytes === undefined ? undefined : readXml(textOfBytes(bytes))
}
const named = (e: Element, name: string): readonly Element[] =>
  [...everyElement(e)].filter((x) => x.name === name || x.name.endsWith(`:${name}`))
export function pivotBoxes(book: WorkbookReader, sheet: SheetReader, replacing?: Pivot): readonly Box[] {
  const ours =
    sheet.parts.pivots?.flatMap((pivot) =>
      pivot.area.fromRow === replacing?.area.fromRow && pivot.area.fromColumn === replacing.area.fromColumn
        ? []
        : (boxIn(sheet, pivot.area) ?? []),
    ) ?? []
  return [...ours, ...importedPivots(book, sheet)]
}
function importedPivots(book: WorkbookReader, sheet: SheetReader): readonly Box[] {
  if (sheet.part === undefined || !book.keptPaths.some((p) => p.includes('pivotTable'))) return []
  const { part } = sheet,
    relations = tree(book, relationsPath(part))
  return (relations === undefined ? [] : named(relations, 'Relationship'))
    .filter((r) => attribute(r, 'Type')?.endsWith('/pivotTable') === true)
    .flatMap((r) => {
      const pivot = tree(book, resolvePath(part, attribute(r, 'Target') ?? ''))
      return (pivot === undefined ? [] : named(pivot, 'location')).flatMap(
        (l) => readSpot(attribute(l, 'ref') ?? '')?.box ?? [],
      )
    })
}
export function pivotReads(book: WorkbookReader, sheet: SheetReader): boolean {
  return book.keptPaths
    .filter((p) => /^(?:.*\/)?pivotCacheDefinition[^/]*\.xml$/.test(p))
    .some((path) => {
      const cache = tree(book, path)
      return (cache === undefined ? [] : named(cache, 'worksheetSource')).some((source) => {
        const on = attribute(source, 'sheet'),
          name = attribute(source, 'name')?.toLowerCase()
        return (
          on?.toLowerCase() === sheet.name.toLowerCase() ||
          (name !== undefined && sheet.parts.tables.some((t) => t.name.toLowerCase() === name))
        )
      })
    })
}
