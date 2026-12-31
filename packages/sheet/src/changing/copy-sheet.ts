import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import { LinkId, SourceId } from '@office/draw'
import { followedChart, isChartName, withoutHiddenNames } from '../calculator/chart-cells.ts'
import { loadFormula, storeFormula } from '../calculator/formula-text.ts'
import { Axis } from '../model/axis.ts'
import { bindSheet } from '../calculator/formula-tokens.ts'
import type { Formula, FormulaPart, StoredFormula } from '../model/cell.ts'
import { RuleId, TableId, columnKey, rowKey, type SheetId, DrawingId } from '../model/ids.ts'
import { rangeTableId } from '../model/pivot-source.ts'
import { filterOwner } from '../model/pivot-status.ts'
import { readAreaName } from '../model/place.ts'
import { type SheetParts } from '../model/sheet-parts.ts'
import { uniqueName } from '../model/table-area.ts'
import { Sheet } from '../model/workbook.ts'
import { formatRuleWith, inputRuleWith, tableWith } from './follow-parts.ts'
import { words } from './lasting.ts'
import type { Recording } from './recording.ts'
import { tableCalled, withTokens } from './table-words.ts'
const readDrawingId = Schema.decodeUnknownSync(DrawingId),
  readKeptXml = Schema.decodeUnknownSync(KeptXml),
  readLinkId = Schema.decodeUnknownSync(LinkId),
  readRuleId = Schema.decodeUnknownSync(RuleId),
  readSourceId = Schema.decodeUnknownSync(SourceId),
  readTableId = Schema.decodeUnknownSync(TableId)

export function copySheet(
  to: Recording,
  from: SheetId,
  id: SheetId,
  name: string,
  after: SheetId | null,
  seed: string,
): void {
  const { book } = to,
    sheet = to.sheet(from),
    { parts } = sheet,
    taken = [
      ...book.sheets.flatMap((s) => s.parts.tables.map((t) => t.name.toString())),
      ...book.names.map((n) => n.name.toString()),
    ],
    renamed = new Map<string, string>()
  for (const table of parts.tables) {
    const next = uniqueName(table.name.replace(/(?<!\d)\d+$/, ''), taken)
    taken.push(next)
    renamed.set(table.name.toLowerCase(), next)
  }
  const own = (formula: Formula): Formula => {
    const isOurs = (p: FormulaPart): boolean =>
      typeof p === 'string' ? p.includes(bindSheet(from)) : p.sheet === from && p.lastSheet === undefined
    const moved = formula.parts.some(isOurs)
      ? {
          ...formula,
          parts: formula.parts.map((p) =>
            !isOurs(p)
              ? p
              : typeof p === 'string'
                ? p.replaceAll(`'${bindSheet(from)}'!`, `'${bindSheet(id)}'!`)
                : { ...p, sheet: id },
          ),
        }
      : formula
    return moved.parts.some(
      (p) => typeof p === 'string' && [...renamed.keys()].some((name) => p.toLowerCase().includes(name)),
    )
      ? withTokens(moved, (t, known) =>
          [...renamed].reduce(
            (token, [name, next]) => (token === t ? tableCalled(token, known, name, next) : token),
            t,
          ),
        )
      : moved
  }
  const kept = (stored: StoredFormula | undefined): StoredFormula | undefined =>
    stored === undefined ? undefined : storeFormula(own(loadFormula(stored)))
  const tables = new Map<TableId, TableId>(),
    copies = new Map<string, DrawingId>()
  const next: SheetParts = {
    ...parts,
    filter: parts.filter,
    inputRules: parts.inputRules.map((r, i) => ({
      ...inputRuleWith(r, kept),
      id: readRuleId(`e_${seed}i${i}`),
    })),
    formatRules: parts.formatRules.map((r, i) => ({
      ...formatRuleWith(r, kept),
      id: readRuleId(`e_${seed}f${i}`),
    })),
    tables: parts.tables.map((t, i) => {
      const { part: _part, ...table } = tableWith(t, kept)
      const copy = readTableId(`b_${seed}${i}`)
      tables.set(t.id, copy)
      return { ...table, id: copy, name: words(renamed.get(t.name.toLowerCase()) ?? t.name) }
    }),
    drawings: parts.drawings.map((d, i) => {
      const copy = readDrawingId(`g_${seed}${i}`)
      copies.set(d.id, copy)
      const own = d.chart === undefined ? d : { ...d, chart: readKeptXml(withoutHiddenNames(d.chart, book)) }
      return { ...followedChart(own, kept), id: copy }
    }),
    pivots: parts.pivots?.map(({ chart, filtersFrom, ...pivot }) => {
      const local = pivot.source === from
      const table = local
        ? pivot.sourceArea === undefined
          ? (tables.get(pivot.table) ?? pivot.table)
          : rangeTableId(id, pivot.sourceArea)
        : pivot.table
      const drawing = chart === undefined ? undefined : copies.get(chart)
      const report = {
        ...pivot,
        table,
        source: local ? id : pivot.source,
        ...(drawing === undefined ? {} : { chart: drawing }),
      }
      if (filtersFrom === undefined) return report
      if (filtersFrom.sheet === from) return { ...report, filtersFrom: { ...filtersFrom, sheet: id } }
      if (!local) return { ...report, filtersFrom }
      const owner = filterOwner(book, filtersFrom)?.pivot
      return { ...report, filter: owner?.filter, dateWindow: owner?.dateWindow }
    }),
    sparklines: parts.sparklines.map((s) => ({ ...s, source: kept(s.source) ?? s.source })),
  }
  const made = new Sheet(id, name, next, {
    rows: new Axis(rowKey, sheet.rows.runs),
    columns: new Axis(columnKey, sheet.columns.runs),
  })
  for (const [row, size] of sheet.rowSizes) made.putRowSize(row, size)
  for (const [column, size] of sheet.columnSizes) made.putColumnSize(column, size)
  for (const [row, line] of sheet.filledRows)
    for (const [column, cell] of line)
      made.putCell(row, column, cell.formula === undefined ? cell : { ...cell, formula: own(cell.formula) })
  to.addSheet(made, after, 'copy')
  const { links, sources } = book.margin
  const copyOf = (at: string): string | undefined =>
    copies.get(at) ?? (readAreaName(at)?.sheet === from ? `${id}${at.slice(from.length)}` : undefined)
  to.citedLinks(
    links.flatMap((l, i) => {
      const at = copyOf(l.at),
        link = readLinkId(`l_${seed}${i}`)
      return at === undefined ? [] : [[link, { ...l, id: link, at: words(at) }] as const]
    }),
  )
  to.sources(
    sources.flatMap((s, i) => {
      const at = copyOf(s.at),
        source = readSourceId(`o_${seed}${i}`)
      return at === undefined ? [] : [[source, { ...s, id: source, at: words(at) }] as const]
    }),
  )
  const there = (formula: Formula): boolean =>
    formula.parts.some((p) => typeof p !== 'string' && p.sheet === from && p.lastSheet === undefined)
  const names = book.names.flatMap((n) => {
    const formula = loadFormula(n.means)
    return n.sheet === from ||
      (n.sheet === undefined &&
        !isChartName(n.name) &&
        there(formula) &&
        !book.names.some((o) => o.sheet === from && o.name.toLowerCase() === n.name.toLowerCase()))
      ? [{ ...n, sheet: id, means: storeFormula(own(formula)) }]
      : []
  })
  if (names.length > 0) to.names([...book.names, ...names])
}
