import type { Place, RawEdit } from '@office/core'
import { openSheet, workedOutAgain } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { randomFrom, type Random } from '../../../sheet/src/changing/random-edits.ts'
import { storeFormula } from '../../../sheet/src/calculator/formula-text.ts'
import { openSnapshot } from '../../../sheet/src/file/snapshot.ts'
import { placeOfCell } from '../../../sheet/src/model/place.ts'
import { shownValue } from '../../../sheet/src/model/cell.ts'
import type { WorkbookReader } from '../../../sheet/src/model/workbook.ts'
import type { Choice } from '../../../server/src/artifacts/merged-parts.ts'
import { Copy, merged, type Answered, type Merged, type typesHere } from './two-sides.ts'

type Sheets = NonNullable<ReturnType<Awaited<ReturnType<typeof typesHere>>['get']>>
interface Seen { readonly content: string | undefined; readonly value: string; readonly at: string; readonly isFormula: boolean }
const heading = [['Line', 'FY25', 'FY26', 'Growth'], ['Rent', 10, 12, '=C2/B2-1'], ['Travel', 20, 18, '=C3/B3-1'], ['Cloud', 30, 45, '=C4/B4-1'], ['Other', 5, 5, '=C5/B5-1'], ['Costs', '=SUM(B2:B5)', '=SUM(C2:C5)', '=C6/B6-1'], ['Sales', 100, 140, '=C7/B7-1'], ['Profit', '=B7-B6', '=C7-C6', '=C8/B8-1']]
const details = [['$ in millions', 'Units', 'Price', 'Worth'], ['North', 4, 2.5, '=B2*C2'], ['South', 6, 3, '=B3*C3'], ['East', 8, 1.5, '=B4*C4'], ['All', '=SUM(B2:B4)', '=D5/B5', '=SUM(D2:D4)'], ['Share of sales', '=D5/Plan!C7', null, null]]
export function baseSheet(type: Sheets): Uint8Array {
  const start = new Copy(type, type.empty('Book'), 'ann')
  if (!start.edits({ edit: 'renameSheet', sheet: 'Sheet1', name: 'Plan' }) || !start.edits({ edit: 'setCells', at: 'Plan!A1', values: heading }, { edit: 'addSheet', name: 'Detail' }, { edit: 'setCells', at: 'Detail!A1', values: details }, { edit: 'setName', name: 'Rate', means: 'Detail!C2' })) throw new Error('The first file cannot be made')
  return start.held.file.save()
}
function editFrom(random: Random): RawEdit {
  const pick = <T>(list: readonly T[]): T => { const one = list[random(list.length)]; if (one === undefined) throw new Error('An empty list'); return one }
  const sheet = pick(['Plan', 'Plan', 'Detail']), most = sheet === 'Plan' ? 8 : 6, row = (): number => 2 + random(most - 1), letter = (): string => pick(['B', 'C']), cell = (): string => `${sheet}!${letter()}${row()}`, number = (): number => 1 + random(60)
  const first = row(), last = Math.min(most, first + random(2)), said: readonly (() => RawEdit)[] = [
    () => ({ edit: 'setCells', at: cell(), values: [[number()]] }), () => ({ edit: 'setCells', at: cell(), values: [[number()]] }), () => ({ edit: 'setCells', at: `${sheet}!B${row()}`, values: [[number(), number()], [number(), number()]] }),
    () => ({ edit: 'setCells', at: cell(), values: [[pick([`=${letter()}${row()}+1`, `=SUM(B2:B${row()})`, '=Rate*2', `=100/${letter()}${row()}`])]] }), () => ({ edit: 'setCells', at: `${sheet}!A${row()}`, values: [[pick(['Food', 'Rent', 'West', 'Other'])]] }),
    () => ({ edit: 'insertRows', before: `${sheet}!${row()}`, values: [[pick(['APAC', 'LATAM']), number(), number()]] }), () => ({ edit: 'deleteRows', rows: `${sheet}!${first}:${last}` }), () => ({ edit: 'clearCells', range: `${sheet}!B${first}:C${last}`, what: 'content' }),
    () => ({ edit: 'setStyle', range: `${sheet}!B${first}:C${last}`, numberFormat: pick(['0.0%', '#,##0', '#,##0,']) }), () => ({ edit: 'setCells', at: 'Detail!A1', values: [[pick(['$ in thousands', '€ in millions'])]] }), () => ({ edit: 'fillCells', range: `${sheet}!B${first}:C${Math.min(most, first + 2)}`, direction: pick(['down', 'right']) }),
    () => ({ edit: 'copyCells', from: `${sheet}!B${first}:C${first}`, to: `${sheet}!B${row()}` }), () => ({ edit: 'moveCells', from: `${sheet}!A${first}:C${first}`, to: `${sheet}!A${10 + random(3)}` }), () => ({ edit: 'replaceText', find: pick(['Rent', 'Other', 'o']), replacement: 'Misc' }),
    () => ({ edit: 'insertColumns', before: `${sheet}!${letter()}`, count: 1 }), () => ({ edit: 'deleteColumns', columns: `${sheet}!${letter()}:${letter()}` }), () => ({ edit: 'sort', range: `${sheet}!A2:C4`, headings: false, oldIsFine: true, by: [{ column: letter(), descending: random(2) === 0 }] }),
    () => ({ edit: 'setName', name: 'Rate', means: `Detail!C${2 + random(3)}` }),
  ]
  return pick(said)()
}
export const editsFrom = (random: Random): readonly RawEdit[] => Array.from({ length: 1 + random(3) }, () => editFrom(random))
const address = (column: number, row: number): string => `${String.fromCharCode(64 + column)}${row}`
function seen(book: WorkbookReader): ReadonlyMap<Place, Seen> {
  const all = new Map<Place, Seen>()
  for (const sheet of book.sheets) for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
    const r = sheet.rows.positionOf(row), c = sheet.columns.positionOf(column)
    if (r === undefined || c === undefined || (cell.typed === null && cell.formula === undefined)) continue
    all.set(placeOfCell(sheet.id, row, column), { content: cell.formula === undefined ? JSON.stringify(cell.typed) : `=${JSON.stringify(storeFormula(cell.formula)).replace(/`[^`]*`|#REF!/g, '§')}`, value: cell.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved' ? doubtful : JSON.stringify(shownValue(cell)), at: `${sheet.name}!${address(c, r)}`, isFormula: cell.formula !== undefined })
  }
  return all
}
const doubtful = '"not certain"'
const isNear = (a: string, b: string): boolean => { const [x, y]: readonly unknown[] = [JSON.parse(a), JSON.parse(b)]; return a === b || (typeof x === 'number' && typeof y === 'number' && Math.abs(x - y) <= 1e-9 * Math.max(1, Math.abs(x))) }
const places = /(Plan|Detail)!([A-Z]*)(\d*)(?::([A-Z]*)(\d*))?/g
function covers({ found }: Answered, at: string | undefined): boolean {
  const [sheet, spot = ''] = (at ?? '').split('!'), letter = spot.replace(/\d/g, ''), row = Number(spot.replace(/\D/g, '')), text = `${found.shownAt} ${found.why}`
  if (text.includes('also puts something new after') || text.includes('more places') || text.includes('a place that was deleted')) return true
  return [...text.matchAll(new RegExp(places, 'g'))].some(([, on, a = '', from = '', b = a, to = from]) => on === sheet && (a === '' || (letter >= a && letter <= b)) && (from === '' || (row >= Number(from) && row <= Number(to))))
}
export interface Pair { readonly before: Uint8Array; readonly ours: readonly RawEdit[]; readonly theirs: readonly RawEdit[] }
export function tried(type: Sheets, { before, ours, theirs }: Pair, random: Random): { readonly faults: readonly string[]; readonly outcome: Merged; readonly shown: ReadonlyMap<string, string> } {
  const main = new Copy(type, before, 'mia'), branch = new Copy(type, before, 'ben')
  for (const edit of ours) main.edits(edit)
  for (const edit of theirs) branch.edits(edit)
  const choose = ({ sides: { choices } }: Answered['found']): Choice => choices[random(choices.length)] ?? 'draft'
  const [old, mine, its] = [before, main.held.file.save(), branch.held.file.save()].map((bytes) => seen(openSnapshot(bytes))), outcome = merged(main, branch, choose), faults: string[] = [], spots = new Map<Place, readonly (string | undefined)[]>()
  for (const key of new Set([old, mine, its].flatMap((m) => [...m?.keys() ?? []]))) spots.set(key, [main, branch].map(({ held }) => held.file.shownAt(key)))
  const untouched = main.held.file.save()
  if (outcome.pieces.length > 0) main.takes(outcome.pieces.map((p) => p.edit)); else if (!Buffer.from(untouched).equals(Buffer.from(main.held.file.save()))) faults.push('looking at it changed the file')
  const bytes = main.held.file.save(), now = seen(openSnapshot(bytes)), again = seen(workedOutAgain(openSheet(bytes)).reader), afresh = new Map([...again.values()].map((s) => [s.at, s.value]))
  for (const { at, value, isFormula } of now.values()) if (isFormula && !isNear(afresh.get(at) ?? 'null', value)) faults.push(`${at} shows ${value}, and a full calculation gives ${afresh.get(at) ?? 'nothing'}`)
  for (const key of new Set([old, mine, its, now].flatMap((m) => [...m?.keys() ?? []]))) {
    const [b, m, d, r] = [old, mine, its, now].map((map) => map?.get(key)), over = outcome.answers.filter((a) => covers(a, m?.at) || covers(a, d?.at) || covers(a, b?.at) || covers(a, r?.at) || spots.get(key)?.some((spot) => covers(a, spot)) === true), at = r?.at ?? m?.at ?? d?.at ?? b?.at ?? key
    const told = `${at}: before ${b?.content ?? '-'}, main ${m?.content ?? '-'}, draft ${d?.content ?? '-'}, merged ${r?.content ?? '-'}`
    const wanted = over.some((a) => a.found.why.includes('moves along')) ? [r?.content] : d?.content === b?.content ? [m?.content, ...(over.some((a) => a.choice === 'draft') ? [d?.content] : [])] : m?.content === b?.content || m?.content === d?.content ? [d?.content, ...(over.some((a) => a.choice === 'main') ? [m?.content] : [])] : over.some((a) => a.found.sides.choices.length > 1 || a.choice === 'main') ? [m?.content, d?.content] : []
    if (!wanted.includes(r?.content)) faults.push(`${over.length === 0 ? 'nobody was told' : 'other than chosen'}, ${told}`)
    if (r?.isFormula === true && b !== undefined && m !== undefined && d !== undefined && [m, d].every((s) => !isNear(s.value, b.value) && !isNear(s.value, r.value)) && over.length === 0) faults.push(`nobody saw the result of both, ${told} ${[b, m, d, r].map((s) => s.value).join(' ')}`)
  }
  return { faults, outcome, shown: new Map([...now.values()].map((s) => [s.at, s.value])) }
}
export interface Fault { readonly seed: number; readonly ours: readonly RawEdit[]; readonly theirs: readonly RawEdit[]; readonly faults: readonly string[]; readonly answers: readonly string[] }
export function faultIn(type: Sheets, before: Uint8Array, seed: number): Fault | undefined {
  const random = randomFrom(seed * 7_919), ours = editsFrom(random), theirs = editsFrom(random), { faults, outcome } = tried(type, { before, ours, theirs }, random)
  return faults.length === 0 ? undefined : { seed, ours, theirs, faults, answers: outcome.answers.map(({ found, choice }) => `${found.shownAt}: ${found.why} [${choice} of ${found.sides.choices.join()}]`) }
}
