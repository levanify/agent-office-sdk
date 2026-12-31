import { Schema } from 'effect'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, contains, meet, shifted } from '../model/boxes.ts'
import type { Area, Cell, StoredFormula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { RuleId } from '../model/ids.ts'
import { loadFormula, moveFormula, referencesIn, storeFormula } from '../calculator/formula-text.ts'
import { commentOn, commentStays } from '../model/comment-place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { filledIn, type Here } from './edit-parts.ts'
import { heldOn, overwritten, whyNoRoom, type Held } from './kept-apart.ts'
import type { Pasted } from './paste.ts'
import { spotName, type WhyNot } from './writing.ts'
import { each, formatRuleWith, inputRuleWith } from './follow-parts.ts'
import type { Recording } from './recording.ts'
import { words } from './lasting.ts'
import { rulesWithout } from './rules-without.ts'
const readRuleId = Schema.decodeUnknownSync(RuleId)

const isFilled = (cell: Cell | undefined): boolean =>
  cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined)
export interface Arriving {
  readonly from: SheetId
  readonly to: SheetId
  readonly source: Box
  readonly rows: number
  readonly columns: number
  readonly seed?: string
  readonly moves?: true
}
export function clearParts(
  to: Recording,
  id: SheetId,
  target: Box,
  what: { readonly rules: boolean; readonly notes: boolean },
): void {
  const sheet = to.sheet(id),
    { parts } = sheet
  const out = (area: Area): boolean => {
    const box = boxIn(sheet, area)
    return box !== undefined && contains(target, box)
  }
  to.part(
    id,
    'merges',
    each(parts.merges, (area) => (out(area) ? undefined : area)),
  )
  if (what.rules) to.part(id, 'formatRules', rulesWithout(to, id, parts.formatRules, target, formatRuleWith))
  if (!what.notes) return
  to.part(id, 'inputRules', rulesWithout(to, id, parts.inputRules, target, inputRuleWith))
  to.part(
    id,
    'links',
    each(parts.links, (link) => (out(link.area) ? undefined : link)),
  )
  to.part(
    id,
    'sparklines',
    each(parts.sparklines, (line) => (out(line.at) ? undefined : line)),
  )
  to.part(
    id,
    'notes',
    each(parts.notes, (note) =>
      out({ fromRow: note.row, toRow: note.row, fromColumn: note.column, toColumn: note.column }) ? undefined : note,
    ),
  )
}
export function whyTwoRemarks(
  book: WorkbookReader,
  { sheet: from, box: source }: Here,
  there: SheetReader,
  rows: number,
  columns: number,
): WhyNot<'in_the_way'> | undefined {
  for (const note of from.parts.notes) {
    const row = from.rows.positionOf(note.row),
      column = from.columns.positionOf(note.column)
    if (
      row === undefined ||
      column === undefined ||
      !contains(source, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    )
      continue
    const spot = { row: there.rows.keyAt(row + rows), column: there.columns.keyAt(column + columns) },
      comment =
        spot.row === undefined || spot.column === undefined
          ? undefined
          : commentOn(book, { sheet: there.id, row: spot.row, column: spot.column })
    if (spot.row !== undefined && spot.column !== undefined && comment !== undefined)
      return {
        reason: 'in_the_way',
        message: `A note comes along. ${commentStays(spotName(there, { row: spot.row, column: spot.column }), comment)}`,
      }
  }
  return undefined
}
export function whyNotArrive(
  book: WorkbookReader,
  { sheet: from, box: source }: Here,
  { sheet, writes }: Pasted,
  bring: { readonly notes: boolean; readonly blocks: readonly Area[] } | undefined,
): WhyNot<'in_the_way' | 'covered'> | undefined {
  const there = book.sheet(sheet),
    targets = there === undefined ? [] : (bring?.blocks ?? []).flatMap((b) => boxIn(there, b) ?? []),
    merges =
      bring === undefined
        ? []
        : from.parts.merges.flatMap((m) => boxIn(from, m) ?? []).filter((m) => contains(source, m))
  if (there === undefined) return undefined
  const coming = targets.flatMap((t) =>
    merges.map((m) => shifted(m, t.fromRow - source.fromRow, t.fromColumn - source.fromColumn)),
  )
  const staying = (): readonly Held[] =>
    targets.reduce(
      (held, target) =>
        bring?.notes === true
          ? overwritten(held, target)
          : held.filter((h) => h.kind !== 'merge' || !contains(target, h.box)),
      heldOn(there),
    )
  const hidden =
    bring?.notes === true
      ? undefined
      : coming.flatMap((m) =>
          [...filledIn(there, m)].filter(
            ({ row, column, at }) =>
              (at.row !== m.fromRow || at.column !== m.fromColumn) && isFilled(there.cell(row, column)),
          ),
        )[0]
  const remarks =
    bring?.notes === true
      ? targets.flatMap(
          (t) =>
            whyTwoRemarks(
              book,
              { sheet: from, box: source },
              there,
              t.fromRow - source.fromRow,
              t.fromColumn - source.fromColumn,
            ) ?? [],
        )[0]
      : undefined
  return (
    remarks ??
    whyNoRoom(there, writes, coming, staying) ??
    (hidden === undefined
      ? undefined
      : {
          reason: 'covered',
          message: `${spotName(there, hidden)} is filled, and the merged cell that is copied would cover it. Empty it first`,
        })
  )
}
export function partsArrive(
  to: Recording,
  { from, to: onto, source, rows, columns, seed = 'm', moves }: Arriving,
  what: { readonly rules: boolean; readonly notes: boolean } = { rules: true, notes: true },
): void {
  const here = to.sheet(from),
    there = to.sheet(onto),
    { parts } = here,
    target = shifted(source, rows, columns)
  let made = 0
  const landed = (area: Area): Area | undefined => {
    const box = boxIn(here, area),
      part = box === undefined ? undefined : meet(box, source)
    return part === undefined ? undefined : areaIn(there, shifted(part, rows, columns))
  }
  const wholly = (area: Area): Area | undefined => {
    const box = boxIn(here, area)
    return box !== undefined && contains(source, box) ? landed(area) : undefined
  }
  const arriving = <T extends { readonly id: RuleId; readonly areas: readonly Area[] }>(
    list: readonly T[],
    based: (rule: T, kept: (f: StoredFormula | undefined) => StoredFormula | undefined) => T,
  ): readonly T[] =>
    list.flatMap((rule) => {
      const areas = rule.areas.flatMap((a) => landed(a) ?? []),
        [was] = rule.areas,
        old = was === undefined ? undefined : boxIn(here, was),
        [next] = areas,
        now = next === undefined ? undefined : boxIn(there, next)
      if (old === undefined || now === undefined) return []
      const by = { rows: now.fromRow - old.fromRow, columns: now.fromColumn - old.fromColumn },
        shift = (f: StoredFormula | undefined): StoredFormula | undefined =>
          f === undefined
            ? undefined
            : storeFormula(moveFormula(loadFormula(f), by, { book: to.book, from: here, to: there }))
      return [{ ...based(rule, shift), id: newRule(to, seed, () => made++), areas }]
    })
  const merges = parts.merges.flatMap((a) => wholly(a) ?? []),
    formatRules = what.rules ? arriving(parts.formatRules, formatRuleWith) : [],
    inputRules = what.notes ? arriving(parts.inputRules, inputRuleWith) : []
  const links = parts.links.flatMap((link) => {
    const area = what.notes ? wholly(link.area) : undefined
    return area === undefined ? [] : [{ ...link, area }]
  })
  const notes = parts.notes.flatMap((note) => {
    const at = what.notes
      ? wholly({ fromRow: note.row, toRow: note.row, fromColumn: note.column, toColumn: note.column })
      : undefined
    return at === undefined ? [] : [{ ...note, row: at.fromRow, column: at.fromColumn }]
  })
  const sparklines = parts.sparklines.flatMap((line) => {
    const at = what.notes ? wholly(line.at) : undefined,
      data = loadFormula(line.source),
      source = moves === true ? data : moveFormula(data, { rows, columns }, { book: to.book, from: here, to: there })
    return at === undefined || referencesIn(source).length === 0
      ? []
      : [
          {
            ...line,
            at,
            source: storeFormula(source),
            ...(line.group === undefined ? {} : { group: words(`${line.group}-${seed}`) }),
          },
        ]
  })
  clearParts(to, onto, target, what)
  const now = to.sheet(onto).parts
  if (merges.length > 0) to.part(onto, 'merges', [...now.merges, ...merges])
  if (formatRules.length > 0) to.part(onto, 'formatRules', [...now.formatRules, ...formatRules])
  if (inputRules.length > 0) to.part(onto, 'inputRules', [...now.inputRules, ...inputRules])
  if (links.length > 0) to.part(onto, 'links', [...now.links, ...links])
  if (notes.length > 0) to.part(onto, 'notes', [...now.notes, ...notes])
  if (sparklines.length > 0) to.part(onto, 'sparklines', [...now.sparklines, ...sparklines])
}
export function newRule(to: Recording, seed: string, next: () => number): RuleId {
  const used = new Set(to.book.sheets.flatMap((s) => [...s.parts.formatRules, ...s.parts.inputRules]).map((r) => r.id))
  for (;;) {
    const id = readRuleId(`e_${seed}${next().toString(36)}`)
    if (!used.has(id)) return id
  }
}
