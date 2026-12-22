import { largest } from '../model/extremes.ts'
import {
  attribute,
  childrenOf,
  element,
  numberAt,
  orderOf,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { withRegion, writeCalculation } from './calculation-settings.ts'
import type { ChangedPackage } from './changed-package.ts'
import { writeNames } from './names.ts'
import type { Opened } from './read-workbook.ts'
import { writePivots } from './write-pivots.ts'
import { sameMeaning } from './write-sheet.ts'
import { joined, replaced, slicesNamed, slicesOf, sliceOf, treesNamed } from './xml-slices.ts'

interface BookSettings {
  readonly now: WorkbookReader
  readonly base: Opened
  readonly out: ChangedPackage
  readonly parts: ReadonlyMap<SheetId, string>
  readonly own: boolean
  readonly blank: WorkbookReader
  readonly recalculate: boolean
  readonly clean: boolean
}

export function writeBookSettings({
  now: current,
  base,
  out,
  parts,
  own,
  blank,
  recalculate,
  clean,
}: BookSettings): boolean {
  const { file, workbook, book } = base,
    order = orderOf('s:CT_Workbook'),
    old = childrenOf(treesNamed(workbook, 'sheets')[0], 'sheet'),
    entries = new Map(
      book.sheets.map((s, i): readonly [SheetId, Element | undefined] => [s.id, own ? old[i] : undefined]),
    )
  let last = largest(
      old.map((e) => numberAt(e, 'sheetId') ?? 0),
      0,
    ),
    next = workbook
  const sheets = current.sheets.map((s) => {
    const e = entries.get(s.id),
      id = e === undefined ? ++last : undefined
    return withAttributes(e ?? element('sheet', { name: s.name }), {
      name: s.name,
      ...(id === undefined ? {} : { sheetId: id }),
      state: s.visibility === 'visible' ? undefined : s.visibility,
      'r:id': out.relate(
        file.workbook,
        s.parts.chartTab === true
          ? 'chartsheet'
          : relationOf(file.parts.relations(file.workbook), parts.get(s.id) ?? ''),
        parts.get(s.id) ?? '',
      ),
    })
  })
  const listed =
      own && book.sheets.length === sheets.length && book.sheets.every((s, i) => current.sheets[i]?.id === s.id),
    changed =
      !listed ||
      book.sheets.some((s, i) => {
        const now = current.sheets[i]
        return s.part === undefined || s.name !== now?.name || s.visibility !== now.visibility
      })
  if (changed) next = replaced(next, ['sheets'], [sliceOf(element('sheets', {}, sheets))], order)
  if (!listed) {
    const ids = new Set(sheets.map((s) => attribute(s, 'r:id')))
    out.keepRelations(file.workbook, (r) => !/\/(worksheet|chartsheet|dialogsheet)$/.test(r.type) || ids.has(r.id))
    next = replaced(
      next,
      ['bookViews'],
      treesNamed(next, 'bookViews').map((v) => sliceOf(bookViews(v, current, book))),
      order,
    )
    next = replaced(
      next,
      ['customWorkbookViews'],
      treesNamed(next, 'customWorkbookViews').map((v) =>
        sliceOf(
          withChildren(
            v,
            childrenOf(v, 'customWorkbookView').map((c) =>
              sheets.some((s) => s.attributes['sheetId'] === c.attributes['activeSheetId'])
                ? c
                : withAttributes(c, { activeSheetId: sheets[0]?.attributes['sheetId'] }),
            ),
          ),
        ),
      ),
      order,
    )
  }
  const defined = slicesNamed(next, 'definedNames')[0],
    names = writeNames(current, own ? book : blank, defined === undefined ? [] : slicesOf(defined.text).children)
  if (names !== undefined)
    next = replaced(
      next,
      ['definedNames'],
      names.length === 0
        ? []
        : [{ name: 'definedNames', text: `<definedNames>${names.map((n) => n.text).join('')}</definedNames>` }],
      order,
    )
  if (
    !sameMeaning(
      { ...current.calculation, day: undefined, moment: undefined, random: 0, zone: '' },
      { ...book.calculation, day: undefined, moment: undefined, random: 0, zone: '' },
    ) ||
    recalculate
  )
    next = replaced(
      next,
      ['calcPr'],
      [sliceOf(writeCalculation(current.calculation, treesNamed(next, 'calcPr')[0], recalculate))],
      order,
    )
  if ((current.structure === undefined) !== (book.structure === undefined)) {
    const existing = treesNamed(next, 'workbookProtection')[0] ?? element('workbookProtection')
    const protection = withAttributes(existing, { lockStructure: current.structure === undefined ? undefined : true })
    next = replaced(
      next,
      ['workbookProtection'],
      Object.keys(protection.attributes).length === 0 ? [] : [sliceOf(protection)],
      order,
    )
  }
  if (current.calculation.currencyRegion !== book.calculation.currencyRegion) {
    const ext = withRegion(treesNamed(next, 'extLst')[0], current.calculation.currencyRegion)
    next = replaced(next, ['extLst'], ext === undefined ? [] : [sliceOf(ext)], order)
  }
  if (current.calculation.date1904 !== book.calculation.date1904)
    next = replaced(
      next,
      ['workbookPr'],
      [
        sliceOf(
          withAttributes(treesNamed(next, 'workbookPr')[0] ?? element('workbookPr'), {
            date1904: current.calculation.date1904 ? true : undefined,
          }),
        ),
      ],
      order,
    )
  if (own && current.outside.length === 0 && book.outside.length > 0) {
    next = replaced(next, ['externalReferences'], [], order)
    out.keepRelations(file.workbook, (r) => !r.type.endsWith('/externalLink'))
  }
  if (!clean) {
    const restored = file.related(file.workbook, 'pivotCacheDefinition').some((r) => !r.external && !out.has(r.target))
    if (restored) next = replaced(next, ['pivotCaches'], [], order)
    const caches = writePivots(current, parts, out, file.workbook, treesNamed(next, 'pivotCaches')[0])
    if (caches !== undefined) next = replaced(next, ['pivotCaches'], [sliceOf(caches)], order)
  }
  if (next !== workbook) out.write(file.workbook, joined(next))
  return changed
}
function bookViews(views: Element, current: WorkbookReader, book: WorkbookReader): Element {
  const { sheets } = current,
    before: readonly SheetReader[] = book.sheets,
    shown = Math.max(
      0,
      sheets.findIndex((s) => s.visibility === 'visible'),
    )
  return withChildren(
    views,
    childrenOf(views, 'workbookView').map((v) => {
      const find = (name: string): number => {
          const id = before[numberAt(v, name) ?? 0]?.id,
            at = sheets.findIndex((s) => s.id === id)
          return at < 0 || sheets[at]?.visibility !== 'visible' ? shown : at
        },
        active = find('activeTab'),
        first = find('firstSheet')
      return withAttributes(v, {
        activeTab: active === 0 ? undefined : active,
        firstSheet: first === 0 ? undefined : Math.min(first, active),
      })
    }),
  )
}
const relationOf = (relations: readonly { readonly target: string; readonly type: string }[], path: string): string => {
  const type = relations.find((r) => r.target === path)?.type
  return type === undefined ? 'worksheet' : type.slice(type.lastIndexOf('/') + 1)
}
