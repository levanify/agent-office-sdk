import { ownData } from '@office/core'
import {
  attribute,
  child,
  childrenOf,
  element,
  flagAt,
  numberAt,
  readXml,
  textOf,
  withAttributes,
  withChild,
  withChildren,
  type Element,
} from '@office/ooxml'
import type { Area } from '../model/cell.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { Page, type SheetParts } from '../model/sheet-parts.ts'
import { readEscaped, writeEscaped } from './escaped-text.ts'
import { refOf, type View } from './places.ts'
import { given, type SheetSource } from './sheet-source.ts'
const ownPage = ownData(Page)

export interface PrintNames {
  readonly areas: readonly Area[]
  readonly rows: Area | undefined
  readonly columns: Area | undefined
}
export function readPage(source: SheetSource, names: PrintNames): Page {
  const options = source.one('printOptions'),
    margins = source.one('pageMargins'),
    setup = source.one('pageSetup'),
    words = source.one('headerFooter'),
    fits = flagAt(child(source.one('sheetPr'), 'pageSetUpPr'), 'fitToPage') ?? false
  const breaks = (name: string): readonly number[] =>
    childrenOf(source.one(name), 'brk').flatMap((b) => numberAt(b, 'id') ?? [])
  const said = (name: string): string | undefined => {
    const e = child(words, name)
    return e === undefined ? undefined : readEscaped(textOf(e))
  }
  return ownPage({
    landscape: attribute(setup, 'orientation') === 'landscape',
    paper: numberAt(setup, 'paperSize') ?? 1,
    ...given('scale', fits ? undefined : numberAt(setup, 'scale')),
    ...(fits ? { fitWide: numberAt(setup, 'fitToWidth') ?? 1, fitTall: numberAt(setup, 'fitToHeight') ?? 1 } : {}),
    margins: {
      left: numberAt(margins, 'left') ?? 0.7,
      right: numberAt(margins, 'right') ?? 0.7,
      top: numberAt(margins, 'top') ?? 0.75,
      bottom: numberAt(margins, 'bottom') ?? 0.75,
      header: numberAt(margins, 'header') ?? 0.3,
      footer: numberAt(margins, 'footer') ?? 0.3,
    },
    ...given('header', said('oddHeader')),
    ...given('footer', said('oddFooter')),
    printAreas: names.areas,
    ...given('repeatRows', names.rows),
    ...given('repeatColumns', names.columns),
    rowBreaks: breaks('rowBreaks').map(rowKey),
    columnBreaks: breaks('colBreaks').map(columnKey),
    centredAcross: flagAt(options, 'horizontalCentered') ?? false,
    centredDown: flagAt(options, 'verticalCentered') ?? false,
    gridLines: flagAt(options, 'gridLines') ?? false,
    headings: flagAt(options, 'headings') ?? false,
    overThenDown: attribute(setup, 'pageOrder') === 'overThenDown',
  })
}

type Old = Element | undefined
const on = (flag: boolean): true | undefined => (flag ? true : undefined)
export const fitsOnPages = (page: Page): boolean => page.fitWide !== undefined || page.fitTall !== undefined
export function writePrintOptions(page: Page, old: Old): readonly Element[] {
  const next = withAttributes(old ?? element('printOptions'), {
    horizontalCentered: on(page.centredAcross),
    verticalCentered: on(page.centredDown),
    gridLines: on(page.gridLines),
    headings: on(page.headings),
  })
  return Object.keys(next.attributes).length === 0 ? [] : [next]
}
export const writeMargins = (page: Page): readonly Element[] => [element('pageMargins', page.margins)]
export function writePageSetup(page: Page, old: Old): readonly Element[] {
  const fits = fitsOnPages(page)
  return [
    element('pageSetup', {
      ...old?.attributes,
      paperSize: page.paper === 1 ? undefined : page.paper,
      scale: fits || page.scale === 100 ? undefined : page.scale,
      orientation: page.landscape
        ? 'landscape'
        : old === undefined
          ? 'portrait'
          : attribute(old, 'orientation') === undefined
            ? undefined
            : 'portrait',
      fitToWidth: fits ? (page.fitWide ?? 0) : old?.attributes['fitToWidth'],
      fitToHeight: fits ? (page.fitTall ?? 0) : old?.attributes['fitToHeight'],
      pageOrder: page.overThenDown ? 'overThenDown' : undefined,
    }),
  ]
}
const headings = ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const
export function writeHeaderFooter(page: Page, old: Old): readonly Element[] {
  const texts: readonly (readonly [string, string | undefined])[] = [
    ['oddHeader', page.header],
    ['oddFooter', page.footer],
  ]
  const next = texts.reduce(
    (e, [name, text]) => {
      const others = withChildren(
        e,
        e.children.filter((c) => typeof c === 'string' || c.name !== name),
      )
      return text === undefined || text === ''
        ? others
        : withChild(others, element(name, {}, [writeEscaped(text)]), headings)
    },
    old ?? element('headerFooter'),
  )
  return next.children.length === 0 ? [] : [next]
}
export function writeBreaks(view: View, name: 'rowBreaks' | 'colBreaks', old: Old): readonly Element[] {
  const { sheet } = view,
    { page } = sheet.parts,
    most = name === 'rowBreaks' ? 16_383 : 1_048_575
  const at =
    name === 'rowBreaks'
      ? page.rowBreaks.flatMap((k) => sheet.rows.positionOf(k) ?? [])
      : page.columnBreaks.flatMap((k) => sheet.columns.positionOf(k) ?? [])
  const kept = new Map(childrenOf(old, 'brk').map((b): readonly [number, Element] => [numberAt(b, 'id') ?? -1, b]))
  const marks = [...new Set(at)]
    .sort((a, b) => a - b)
    .map((id) => kept.get(id) ?? element('brk', { id, max: most, man: true }))
  return marks.length === 0
    ? []
    : [
        element(
          name,
          { count: marks.length, manualBreakCount: marks.filter((m) => flagAt(m, 'man') === true).length },
          marks,
        ),
      ]
}

export function readProtection(source: SheetSource, names: readonly string[], keep: (e: Element) => string): unknown {
  const e = source.one('sheetProtection')
  if (e === undefined || flagAt(e, 'sheet') !== true) return null
  return { allowed: names.filter((name) => !(flagAt(e, name) ?? !openUnlessSaid.has(name))), kept: keep(e) }
}
const openUnlessSaid: ReadonlySet<string> = new Set([
  'objects',
  'scenarios',
  'selectLockedCells',
  'selectUnlockedCells',
])
export function writeProtection(protection: SheetParts['protection'], names: readonly string[]): readonly Element[] {
  if (protection === null) return []
  const allowed = new Set<string>(protection.allowed)
  const flags = Object.fromEntries(
    names.map((name) => {
      const open = allowed.has(name),
        usual = openUnlessSaid.has(name)
      return [name, open === usual ? undefined : !open]
    }),
  )
  return [
    withAttributes(protection.kept === undefined ? element('sheetProtection') : readXml(protection.kept), {
      sheet: true,
      ...flags,
    }),
  ]
}

export const pageMeaning = (view: View): Readonly<Record<string, unknown>> => {
  const { page } = view.sheet.parts,
    { sheet } = view
  return {
    ...page,
    printAreas: page.printAreas.map((a) => refOf(sheet, a)),
    repeatRows: undefined,
    repeatColumns: undefined,
    rowBreaks: undefined,
    columnBreaks: undefined,
  }
}
