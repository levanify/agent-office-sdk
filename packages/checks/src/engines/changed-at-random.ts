import type { RawEdit } from '@office/core'
import type { WorkbookReader } from '@office/sheet'
import { agree } from '../../../sheet/src/calculator/agreeing.ts'
import { Calculator, calculatorOf } from '../../../sheet/src/calculator/calculate.ts'
import { contextOf, type OpenSheet } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { columnLetters, quotedSheet } from '../../../sheet/src/model/address.ts'
import type { Scalar } from '../../../sheet/src/model/cell.ts'
import { Workbook } from '../../../sheet/src/model/open-workbook.ts'
import type { Turns } from '../long-runs/turns.ts'

const atNine = { now: '2026-01-01T09:00:00', fresh: 'no' } as const, ours = 'Long run', names = ['Run_one', 'Run_two'] as const, rows = 12
interface Place { readonly sheet: number; readonly row: number; readonly column: number }
export interface Ground { readonly inputs: readonly Place[]; readonly formulas: readonly Place[]; readonly sheets: number }
export interface Changed { readonly wrong: string | undefined; readonly counts: Readonly<Record<string, number>> }
const told = ({ sheet, row, column }: Place): string => `${sheet + 1}!R${row}C${column}`
const onSheet = (book: WorkbookReader, { sheet, row, column }: Place): string => `${quotedSheet(book.sheets[sheet]?.name ?? '')}!${columnLetters(column)}${row}`
const isLoop = (value: Scalar, other: Scalar): boolean => typeof value === 'number' && typeof other === 'number' && Math.abs(value - other) <= 1e-2 * Math.max(1, Math.abs(value), Math.abs(other))

export function groundOf(book: WorkbookReader): Ground {
  const inputs: Place[] = [], formulas: Place[] = []
  for (const [sheet, on] of book.sheets.entries()) for (const [rowKey, cells] of on.filledRows) for (const [columnKey, cell] of cells) {
    const row = on.rows.positionOf(rowKey), column = on.columns.positionOf(columnKey)
    if (row === undefined || column === undefined || cell.spilledFrom !== undefined) continue
    if (cell.formula?.kind === 'plain') formulas.push({ sheet, row, column })
    else if (cell.formula === undefined && typeof cell.typed === 'number') inputs.push({ sheet, row, column })
  }
  return { inputs, formulas, sheets: book.sheets.length }
}
export function unlikeAFullCalculation(book: WorkbookReader): string | undefined {
  if (!(book instanceof Workbook) || calculatorOf(book)?.settled !== true) return 'The workbook is not settled after the change'
  const fresh = new Calculator(book), { cells, ripple } = fresh.workings
  const inLoop = new Set<string>(), loops = new Set(fresh.loops().map((p) => `${p.sheet}/${p.row}/${p.column}`))
  ripple.from([...cells.all].filter((n) => loops.has(n.name)), (node) => { inLoop.add(node.name) })
  for (const node of cells.all) {
    if (!node.calculates || node.state !== 'calculated') continue
    const { sheetId, rowKey, columnKey, sheet, row, column } = node.at, result = book.sheet(sheetId)?.cell(rowKey, columnKey)?.result, place = told({ sheet, row, column })
    if (result?.state !== 'calculated') return `${place} is ${result?.state ?? 'empty'} after the change, and a full calculation works it out`
    if (agree(result.value, node.value) || (loops.has(node.name) || inLoop.has(node.name)) && isLoop(result.value, node.value)) continue
    return `${place} is not what a full calculation gives${inLoop.has(node.name) ? ', in or after a circle' : ''}`
  }
  return undefined
}
export function changeAtRandom(file: OpenSheet, turns: Turns, length: number): Changed {
  const start = file.reader, { inputs, formulas } = groundOf(start), counts: Record<string, number> = {}, undo: Parameters<OpenSheet['accept']>[0][] = []
  const random = (most: number): number => turns.next() % most, one = (places: readonly Place[]): Place => places[random(Math.max(1, places.length))] ?? { sheet: 0, row: 1, column: 1 }
  const add = (kind: string): void => { counts[kind] = (counts[kind] ?? 0) + 1 }, own = (column: string): string => `${quotedSheet(ours)}!${column}${random(rows) + 1}`
  const asks = (edits: readonly RawEdit[], step: number): boolean => { const done = file.request(edits, contextOf('u_1', `r${step}x`), atNine); if ('refusal' in done) return false; undo.push(done.undo); return true }
  const set = (at: string, value: unknown): RawEdit => ({ edit: 'setCells', at, values: [[value]], linksMayGo: true }), near = (): string => onSheet(file.reader, random(2) === 0 ? one(inputs) : one(formulas)), steered = (): string => onSheet(file.reader, one(inputs))
  const number = (place: Place): number => { const sheet = file.reader.sheets[place.sheet], row = sheet?.rows.keyAt(place.row), column = sheet?.columns.keyAt(place.column), typed = row === undefined || column === undefined ? undefined : sheet?.cell(row, column)?.typed; return typeof typed === 'number' ? typed : 1 }
  const kinds: readonly (readonly [string, number, () => { readonly says: string; readonly edits: readonly RawEdit[] }])[] = [
    ['numbers', 5, () => { const at = one(inputs), was = number(at); return { says: told(at), edits: [set(onSheet(file.reader, at), [0, was === 0 ? 1 : was * 1.1, -was, was + 1][random(4)])] } }],
    ['formulas copied', 3, () => { const from = one(formulas), to = one(formulas.filter((f) => f.sheet === from.sheet)); return { says: `${told(from)} to ${told(to)}`, edits: [{ edit: 'copyCells', from: onSheet(file.reader, from), to: onSheet(file.reader, to), what: 'formulas', linksMayGo: true, oldIsFine: true }] } }],
    ['names', 2, () => ({ says: 'a name means another cell', edits: [{ edit: 'setName', name: names[random(names.length)] ?? names[0], means: near() }, set(own('C'), `=SUM(${names[random(names.length)] ?? names[0]})+1`)].slice(0, 1 + random(2)) })],
    ['steering', 3, () => ({ says: 'a number that says where OFFSET and INDIRECT read', edits: [set(own('A'), random(9))] })],
    ['references', 3, () => { const at = steered(), cut = at.lastIndexOf('!'), sheet = at.slice(0, cut), cell = at.slice(cut + 1), letters = cell.replace(/\d+$/, ''), row = cell.slice(letters.length); return { says: 'a formula that looks elsewhere', edits: [set(own('B'), [`=SUM(OFFSET(${at},${own('A')},0,2,1))`, `=N(INDIRECT("${sheet.replaceAll('"', '""')}!${letters}"&(${row}+${own('A')})))`, `=INDEX(${sheet}!${letters}1:${letters}${Number(row) + 8},1+${own('A')})`][random(3)])] } }],
    ['into the model', 1, () => { const at = one(inputs); return { says: told(at), edits: [set(onSheet(file.reader, at), `=N(${own('B')})*0.001+${number(at)}`)] } }],
    ['circles', 2, () => { const row = random(rows) + 1, here = quotedSheet(ours); return { says: `a circle in row ${row}`, edits: random(3) === 0 ? [set(`${here}!D${row}`, random(9))] : [set(`${here}!D${row}`, `=E${row}*0.5+A${row}`), set(`${here}!E${row}`, `=D${row}*0.25+${own('B')}*0+1`)] } }],
  ]
  const weights = kinds.flatMap((kind) => Array.from({ length: kind[1] }, () => kind))
  if (!asks([{ edit: 'addSheet', name: ours }, { edit: 'setCalculation', loops: true, loopCount: 100, loopChange: 1e-9 }, ...names.map((name) => ({ edit: 'setName', name, means: `${quotedSheet(ours)}!A1` })), { edit: 'setCells', at: `${quotedSheet(ours)}!A1`, values: Array.from({ length: rows }, (_, i) => [i % 4, 1]) }], -1)
    && !asks([{ edit: 'addSheet', name: ours }, ...names.map((name) => ({ edit: 'setName', name, means: `${quotedSheet(ours)}!A1` })), { edit: 'setCells', at: `${quotedSheet(ours)}!A1`, values: Array.from({ length: rows }, (_, i) => [i % 4, 1]) }], -2)) return { counts, wrong: 'The sheet for the run was refused' }
  const inCircles = (): number => calculatorOf(file.reader)?.loops().length ?? 0, takeBack = (): void => { const last = undo.pop(); if (last !== undefined) { file.accept(last, atNine, {}, 'undo'); add('new circles taken back') } }
  for (const step of turns.steps(length)) {
    const [kind, , make] = weights[random(weights.length)] ?? ['none', 0, () => ({ says: '', edits: [] })], last = random(6) === 0 && undo.length > 1 ? undo.pop() : undefined
    if (last !== undefined) { turns.say('undo'); add('undone'); file.accept(last, atNine, {}, 'undo') } else { const { says, edits } = make(), circles = inCircles(); turns.say(`${kind}: ${says}`); add(asks(edits, step) ? kind : 'refused'); if (kind !== 'circles' && inCircles() > circles) takeBack() }
    const wrong = unlikeAFullCalculation(file.reader)
    if (wrong !== undefined) return { counts, wrong: `After change ${step + 1} (${last === undefined ? kind : 'undo'}): ${wrong}` }
    add('compared')
  }
  return { counts, wrong: undefined }
}
