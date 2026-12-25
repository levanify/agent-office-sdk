import { writeCellWatches } from './cell-watches.ts'
import { writeScenarios } from './scenarios.ts'
import {
  attribute,
  element,
  elementsOf,
  namespaceOf,
  orderOf,
  tagEnd,
  withAttributes,
  type Element,
} from '@office/ooxml'
import { protections } from '../model/sheet-parts.ts'
import { columnRuns, writeColumnSizes } from './column-sizes.ts'
import { filterMeaning, writeFilter } from './filters.ts'
import { formatRulesMeaning, writeFormatRules, type RuleLooks } from './format-rules.ts'
import { inputRulesMeaning, writeInputRules } from './input-rules.ts'
import { linksMeaning, writeLinks, writeMerges } from './links.ts'
import type { LinkedCells } from './linked-cells.ts'
import { movedObjects } from './moved-controls.ts'
import { movedRefs } from './moved-refs.ts'
import {
  fitsOnPages,
  pageMeaning,
  writeBreaks,
  writeHeaderFooter,
  writeMargins,
  writePageSetup,
  writePrintOptions,
  writeProtection,
} from './page-setup.ts'
import type { View } from './places.ts'
import { outlineVisibility } from './outline-visibility.ts'
import { extensions } from './sheet-source.ts'
import {
  paneOrigin,
  paneMoved,
  outlineLevels,
  writeSheetFormat,
  writeSheetProperties,
  writeSheetViews,
} from './sheet-view.ts'
import { sparklinesMeaning, writeSparklines } from './sparklines.ts'
import type { WrittenCells } from './write-cells.ts'
import { joined, replaced, slicesNamed, sliceOf, treesNamed, type Slice, type Sliced } from './xml-slices.ts'

export interface SheetLinks {
  readonly hyperlink: (target: string) => string
  readonly drawing: string | undefined
  readonly shapes: string | undefined
  readonly tables: readonly string[] | undefined
  readonly linked: LinkedCells
}
export interface Looks extends RuleLooks {
  readonly number: (n: number) => number
}
export interface SheetChange {
  readonly now: View
  readonly before: View
  readonly sliced: Sliced
  readonly cells: WrittenCells | undefined
  readonly looks: Looks
  readonly links: SheetLinks
}
type Old = Element | undefined
const inOrder = (_: string, value: unknown): unknown =>
  typeof value === 'object' && value !== null && !Array.isArray(value)
    ? Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1)))
    : value
export const sameMeaning = (a: unknown, b: unknown): boolean =>
  JSON.stringify(a) === JSON.stringify(b) || JSON.stringify(a, inOrder) === JSON.stringify(b, inOrder)

export function writeSheet({ now, before, sliced, cells, looks, links }: SheetChange): string | undefined {
  const order = orderOf('s:CT_Worksheet')
  let next = cells === undefined ? sliced : withCells(sliced, cells)
  const put = (name: string, make: (old: Old) => readonly Element[]): void => {
    const old = treesNamed(next, name),
      made = make(old[0])
    if (old.length > 0 || made.length > 0) next = replaced(next, [name], made.map(sliceOf), order)
  }
  const when = (meaning: (view: View) => unknown, name: string, make: (old: Old) => readonly Element[]): void => {
    if (!sameMeaning(meaning(now), meaning(before))) put(name, make)
  }
  const moved = !now.sheet.rows.untouched || !now.sheet.columns.untouched
  if (moved)
    for (const name of following)
      put(name, (old) => {
        const at = old === undefined ? undefined : movedRefs(old, now)
        return at === undefined ? [] : [at]
      })
  const objects = next.children.map((c) => movedObjects(c, now.sheet, links.linked))
  if (objects.some((c, i) => c !== next.children[i])) next = { ...next, children: objects }
  if (cells !== undefined) put('dimension', () => [element('dimension', { ref: cells.dimension })])
  when(
    ({ sheet }) => [
      sheet.parts.view.tabColour,
      sheet.parts.view.summaryAbove,
      sheet.parts.view.summaryLeft,
      fitsOnPages(sheet.parts.page),
      sheet.parts.oldFormulaRules === true,
    ],
    'sheetPr',
    (old) => writeSheetProperties(now, old),
  )
  const visible = ({ sheet }: View) => ({
    ...sheet.parts.view,
    tabColour: undefined,
    watches: undefined,
    foreignWatches: undefined,
  })
  const changed = !sameMeaning(visible(now), visible(before))
  if (changed || now.sheet.parts.view.frozenRows > 0 || now.sheet.parts.view.frozenColumns > 0) {
    const shifted = treesNamed(next, 'sheetViews')[0]
    const origin = paneOrigin(now, before, moved ? treesNamed(sliced, 'sheetViews')[0] : shifted, shifted)
    if (changed || paneMoved(shifted, origin)) put('sheetViews', (old) => writeSheetViews(now, old, origin))
  }
  when(
    (view) => [view.sheet.parts.standardWidth, view.sheet.parts.standardHeight, outlineLevels(view)],
    'sheetFormatPr',
    (old) => writeSheetFormat(now, old, before),
  )
  when(columnRuns, 'cols', () =>
    writeColumnSizes(now).map((cols) => ({
      ...cols,
      children: elementsOf(cols).map((c) =>
        c.attributes['style'] === undefined
          ? c
          : withAttributes(c, { style: looks.number(Number(c.attributes['style'])) }),
      ),
    })),
  )
  when(writeCellWatches, 'cellWatches', () => writeCellWatches(now))
  when(writeScenarios, 'scenarios', () => writeScenarios(now))
  when(
    ({ sheet }) => sheet.parts.protection,
    'sheetProtection',
    () => writeProtection(now.sheet.parts.protection, protections),
  )
  when(
    (view) => (view.sheet.parts.filter === null ? null : filterMeaning(view.sheet.parts.filter, view)),
    'autoFilter',
    () => {
      const { filter } = now.sheet.parts,
        written = filter === null ? undefined : writeFilter(filter, now, looks)
      return written === undefined ? [] : [written]
    },
  )
  when(writeMerges, 'mergeCells', () => writeMerges(now))
  when(linksMeaning, 'hyperlinks', () => writeLinks(now, links.hyperlink))
  writePage(when, now)
  when(
    (view) => writeBreaks(view, 'rowBreaks', undefined),
    'rowBreaks',
    (old) => writeBreaks(now, 'rowBreaks', old),
  )
  when(
    (view) => writeBreaks(view, 'colBreaks', undefined),
    'colBreaks',
    (old) => writeBreaks(now, 'colBreaks', old),
  )
  const id = (name: string, wanted: string | undefined): void => {
    if (attribute(treesNamed(next, name)[0], 'r:id') !== wanted)
      put(name, () => (wanted === undefined ? [] : [element(name, { 'r:id': wanted })]))
  }
  id('drawing', links.drawing)
  id('legacyDrawing', links.shapes)
  const { tables } = links
  if (tables !== undefined)
    put('tableParts', () =>
      tables.length === 0
        ? []
        : [
            element(
              'tableParts',
              { count: tables.length },
              tables.map((t) => element('tablePart', { 'r:id': t })),
            ),
          ],
    )
  next = writeRules(next, now, before, looks)
  return next === sliced ? undefined : joined(next)
}
const following = [
  'sheetViews',
  'protectedRanges',
  'sortState',
  'customSheetViews',
  'cellWatches',
  'ignoredErrors',
] as const
type When = (meaning: (view: View) => unknown, name: string, make: (old: Old) => readonly Element[]) => void
function writePage(when: When, now: View): void {
  const { page } = now.sheet.parts,
    part =
      (...names: readonly string[]) =>
      (view: View): unknown => {
        const all = pageMeaning(view)
        return names.map((n) => all[n])
      }
  when(part('centredAcross', 'centredDown', 'gridLines', 'headings'), 'printOptions', (old) =>
    writePrintOptions(page, old),
  )
  when(part('margins'), 'pageMargins', () => writeMargins(page))
  when(part('landscape', 'paper', 'scale', 'fitWide', 'fitTall', 'overThenDown'), 'pageSetup', (old) =>
    writePageSetup(page, old),
  )
  when(part('header', 'footer'), 'headerFooter', (old) => writeHeaderFooter(page, old))
}
export const placeOfCells = '\u0000'
function withCells(sliced: Sliced, cells: WrittenCells): Sliced {
  return {
    ...sliced,
    children: sliced.children.map((c) => {
      if (c.name !== 'sheetData') return c
      const open = c.text.slice(0, tagEnd(c.text, 0))
      return {
        name: c.name,
        text:
          cells.bytes.length === 0
            ? '<sheetData/>'
            : `${open.endsWith('/>') ? `${open.slice(0, -2)}>` : open}${placeOfCells}</sheetData>`,
      }
    }),
  }
}

function writeRules(sliced: Sliced, now: View, before: View, looks: Looks): Sliced {
  const order = orderOf('s:CT_Worksheet'),
    rules = !sameMeaning(formatRulesMeaning(now), formatRulesMeaning(before)),
    inputs = !sameMeaning(inputRulesMeaning(now), inputRulesMeaning(before)),
    lines = !sameMeaning(sparklinesMeaning(now), sparklinesMeaning(before))
  const written = rules ? writeFormatRules(now, looks) : undefined
  let next = sliced
  if (written !== undefined && (written.plain.length > 0 || slicesNamed(next, 'conditionalFormatting').length > 0))
    next = replaced(next, ['conditionalFormatting'], written.plain.map(sliceOf), order)
  if (inputs) next = replaced(next, ['dataValidations'], writeInputRules(now).map(sliceOf), order)
  const outlines = outlineVisibility(now.sheet),
    changed = !sameMeaning(outlines, outlineVisibility(before.sheet))
  if (!rules && !inputs && !lines && !changed) return next
  const list = treesNamed(next, 'extLst')[0],
    old = list === undefined ? [] : elementsOf(list),
    known =
      (uri: string) =>
      (e: Element): boolean =>
        (e.attributes['uri'] ?? '').toLowerCase() === uri.toLowerCase()
  const inside = (uri: string, content: Element | undefined): Element | undefined => {
    if (content === undefined) return undefined
    const was = old.find(known(uri))
    return { ...(was ?? element('ext', { uri, 'xmlns:x14': namespaceOf('x14') })), children: [content] }
  }
  const main = 'http://schemas.microsoft.com/office/excel/2006/main',
    own: (readonly [string, Element | undefined])[] = []
  if (written !== undefined)
    own.push([
      extensions.formatRules,
      inside(
        extensions.formatRules,
        written.newer.length === 0
          ? undefined
          : element(
              'x14:conditionalFormattings',
              {},
              written.newer.map((e) => withAttributes(e, { 'xmlns:xm': main })),
            ),
      ),
    ])
  if (changed) own.push([extensions.outlines, inside(extensions.outlines, outlines)])
  if (inputs) own.push([extensions.inputRules, undefined])
  if (lines)
    own.push([
      extensions.sparklines,
      inside(
        extensions.sparklines,
        writeSparklines(now, old.filter(known(extensions.sparklines)).flatMap(elementsOf)[0]),
      ),
    ])
  const replacedOnes = old.flatMap((e) => {
      const mine = own.find(([uri]) => known(uri)(e))
      return mine === undefined ? [e] : (mine[1] ?? [])
    }),
    added = own.flatMap(([uri, e]) => (e === undefined || old.some(known(uri)) ? [] : [e]))
  const all = [...replacedOnes, ...added]
  const slices: readonly Slice[] = all.length === 0 ? [] : [sliceOf({ ...(list ?? element('extLst')), children: all })]
  return slices.length === 0 && list === undefined ? next : replaced(next, ['extLst'], slices, order)
}
