import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import {
  attribute,
  elementsOf,
  everyElement,
  readXml,
  relationsPath,
  resolvePath,
  textOfBytes,
  withAttributes,
  writeXml,
  type Element,
} from '@office/ooxml'
import { Step } from '../changing/step.ts'
import { readSpot, type Box } from '../model/address.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { trioOf } from './parts-that-differ.ts'
import type { SheetPair } from './structure.ts'
import { meaningOf } from './xml-meaning.ts'
import type { Taking } from './taking.ts'
const readStep = Schema.decodeUnknownSync(Step)

interface Part {
  readonly path: string
  readonly tree: Element
}
interface Pivot {
  readonly name: string
  readonly table: Part
  readonly cache: Part | undefined
  readonly records: Part | undefined
  readonly box: Box | undefined
}
const local = (e: Element): string => e.name.slice(e.name.indexOf(':') + 1)
const quiet: ReadonlySet<string> = new Set([
  'cacheId',
  'r:id',
  'id',
  'uid',
  'xr:uid',
  'createdVersion',
  'updatedVersion',
  'minRefreshableVersion',
  'refreshedVersion',
  'refreshedBy',
  'refreshedDate',
  'refreshedDateIso',
  'mc:Ignorable',
  'applyNumberFormats',
  'applyBorderFormats',
  'applyFontFormats',
  'applyPatternFormats',
  'applyAlignmentFormats',
  'applyWidthHeightFormats',
  'recordCount',
  'invalid',
  'refreshOnLoad',
  'saveData',
])
const meaning = (e: Element): unknown =>
  meaningOf(e, { elements: new Set(['extLst']), attributes: (name) => quiet.has(name) })
const isSame = (a: Part | undefined, b: Part | undefined): boolean =>
  a === undefined || b === undefined ? a === b : JSON.stringify(meaning(a.tree)) === JSON.stringify(meaning(b.tree))
function part(book: WorkbookReader, path: string): Part | undefined {
  const bytes = book.keptPart(path)
  return bytes === undefined ? undefined : { path, tree: readXml(textOfBytes(bytes)) }
}
function related(book: WorkbookReader, from: string, kind: string): readonly Part[] {
  const relations = part(book, relationsPath(from))
  return (relations === undefined ? [] : [...everyElement(relations.tree)])
    .filter((r) => attribute(r, 'Type')?.endsWith(`/${kind}`) === true)
    .flatMap((r) => part(book, resolvePath(from, attribute(r, 'Target') ?? '')) ?? [])
}
function pivotsOn(book: WorkbookReader, sheet: SheetReader): readonly Pivot[] {
  if (sheet.part === undefined || !book.keptPaths.some((p) => p.includes('pivotTable'))) return []
  return related(book, sheet.part, 'pivotTable').map((table) => {
    const [cache] = related(book, table.path, 'pivotCacheDefinition'),
      [records] = cache === undefined ? [] : related(book, cache.path, 'pivotCacheRecords'),
      location = elementsOf(table.tree).find((e) => local(e) === 'location')
    return {
      name: attribute(table.tree, 'name') ?? '',
      table,
      cache,
      records,
      box: readSpot(attribute(location, 'ref') ?? '')?.box,
    }
  })
}
const over = (here: Part, came: Part, ...own: readonly string[]): KeptXml =>
  Schema.decodeUnknownSync(KeptXml)(
    writeXml(
      withAttributes(
        came.tree,
        Object.fromEntries(
          own.flatMap((name) => {
            const value = here.tree.attributes[name]
            return value === undefined ? [] : [[name, value]]
          }),
        ),
      ),
    ),
  )
export function takePivots(taking: Taking, pair: SheetPair): readonly Box[] {
  const all = trioOf(taking, pair)
  if (all === undefined) return []
  const here = pivotsOn(taking.mine.reader, all.mine),
    gave = pivotsOn(taking.gave.reader, all.gave),
    came = pivotsOn(taking.came, all.came),
    stay: Box[] = []
  for (const now of came)
    if (!gave.some((g) => g.name === now.name))
      taking.note(
        `The new pivot table "${now.name}" on "${all.mine.name}" was taken over as plain numbers. A pivot table can only be made in Excel and uploaded as a new file`,
      )
  for (const was of gave) {
    const now = came.find((c) => c.name === was.name),
      own = here.find((h) => h.name === was.name)
    if (own === undefined) continue
    if (now === undefined) {
      if (own.box !== undefined) stay.push(own.box)
      taking.note(`The pivot table "${was.name}" on "${all.mine.name}" is not in the file any more. It stays here`)
      continue
    }
    const swaps = (
      [
        ['table', ['cacheId']],
        ['cache', ['r:id']],
        ['records', []],
      ] as const
    ).flatMap(([which, keeps]) => {
      const before = was[which],
        after = now[which],
        mine = own[which]
      return isSame(before, after) || after === undefined || mine === undefined
        ? []
        : [{ do: 'kept', path: mine.path, from: writeXml(mine.tree), to: over(mine, after, ...keeps) }]
    })
    if (swaps.length > 0)
      taking.steps(
        swaps.map((s) => readStep(s)),
        `The change of the pivot table "${was.name}"`,
      )
  }
  return stay
}
