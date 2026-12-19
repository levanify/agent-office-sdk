import { isRefusal, type Place, type RawEdit } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { cellAt } from '../artifacts/merged-parts.ts'
import type { Served } from '../artifacts/open-file.ts'
import { Copy, merged, opens, type Answered, type Merged } from '../artifacts/two-sides.ts'

export type Random = (most: number) => number
export function randomFrom(seed: number): Random {
  let state = seed
  return (most) => { state = (state * 48_271) % 2_147_483_647; return state % most }
}
interface Seen { readonly content: string; readonly value: unknown; readonly at: string; readonly isFormula: boolean }
const heading: readonly (readonly (string | number)[])[] = [['Line', 'FY25', 'FY26', 'Growth'], ['Rent', 10, 12, '=C2/B2-1'], ['Travel', 20, 18, '=C3/B3-1'], ['Cloud', 30, 45, '=C4/B4-1'], ['Other', 5, 5, '=C5/B5-1'], ['Costs', '=SUM(B2:B5)', '=SUM(C2:C5)', '=C6/B6-1'], ['Sales', 100, 140, '=C7/B7-1'], ['Profit', '=B7-B6', '=C7-C6', '=C8/B8-1']]
const details: readonly (readonly (string | number | null)[])[] = [['$ in millions', 'Units', 'Price', 'Worth'], ['North', 4, 2.5, '=B2*C2'], ['South', 6, 3, '=B3*C3'], ['East', 8, 1.5, '=B4*C4'], ['All', '=SUM(B2:B4)', '=D5/B5', '=SUM(D2:D4)'], ['Share of sales', '=D5/Plan!C7', null, null]]
export function baseSheet(type: Served): Uint8Array {
  const start = new Copy(type, type.empty('Book'), 'ann')
  if (!start.edits({ edit: 'renameSheet', sheet: 'Sheet1', name: 'Plan' }) || !start.edits({ edit: 'setCells', at: 'Plan!A1', values: heading }, { edit: 'addSheet', name: 'Detail' }, { edit: 'setCells', at: 'Detail!A1', values: details }, { edit: 'setName', name: 'Rate', means: 'Detail!C2' })) throw new Error('The first file cannot be made')
  return start.held.file.save()
}
export function editFrom(random: Random): RawEdit {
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
const sheets = ['Plan', 'Detail'] as const, certain: ReadonlySet<string> = new Set(['typed', 'calculated', 'saved'])
function seen({ held }: Copy): ReadonlyMap<Place, Seen> {
  return new Map(sheets.flatMap((name) => { const all = held.file.placeOf(name); return all === undefined ? [] : [...held.file.contentIn(all)] }).toSorted(([a], [b]) => a.localeCompare(b)).map(([place, content]): [Place, Seen] => {
    const cell = cellAt(held, place)
    return [place, { content, value: cell === undefined || !certain.has(cell.state) ? 'not certain' : cell.error ?? cell.value ?? null, at: held.file.shownAt(place) ?? place, isFormula: content.startsWith('=') }]
  }))
}
function fullyCalculated(type: Served, { held }: Copy): ReadonlyMap<string, unknown> {
  const gave = held.file.writeOffice({ copy: 'full', format: 'office', place: undefined, title: 'Book' })
  if (isRefusal(gave)) throw new Error(gave.message)
  const parts = OfficePackage.open(gave.bytes)
  for (const path of parts.paths.filter((p) => p.includes('worksheets/') && p.endsWith('.xml'))) parts.setBytes(path, new TextEncoder().encode((parts.text(path) ?? '').replaceAll(/(<\/f>|<f [^<>]*\/>)<v>[^<]*<\/v>/g, '$1')))
  const afresh = new Copy(type, opens(type, parts.save(), 'Book.xlsx'), 'ann')
  if (!afresh.edits({ edit: 'recalculate' })) throw new Error('The copy cannot be calculated')
  return new Map([...seen(afresh).values()].map(({ at, value }) => [at, value]))
}
const isNear = (a: unknown, b: unknown): boolean => a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a)))
function covers({ found }: Answered, at: string | undefined): boolean {
  const [sheet, spot = ''] = (at ?? '').split('!'), letter = spot.replace(/\d/g, ''), row = Number(spot.replace(/\D/g, '')), text = `${found.shownAt} ${found.why}`
  if (text.includes('also puts something new after') || text.includes('more places') || text.includes('a place that was deleted')) return true
  return [...text.matchAll(/(Plan|Detail)!([A-Z]*)(\d*)(?::([A-Z]*)(\d*))?/g)].some(([, on, a = '', from = '', b = a, to = from]) => on === sheet && (a === '' || (letter >= a && letter <= b)) && (from === '' || (row >= Number(from) && row <= Number(to))))
}
export interface Pair { readonly before: Uint8Array; readonly ours: readonly RawEdit[]; readonly theirs: readonly RawEdit[] }
export function tried(type: Served, { before, ours, theirs }: Pair, random: Random): { readonly faults: readonly string[]; readonly outcome: Merged } {
  const start = new Copy(type, before, 'ann'), main = new Copy(type, before, 'mia'), alone = new Copy(type, before, 'mia'), branch = new Copy(type, before, 'ben'), faults: string[] = []
  for (const edit of ours) { main.edits(edit); alone.edits(edit) }
  for (const edit of theirs) branch.edits(edit)
  const [old, mine, its] = [start, alone, branch].map(seen), outcome = merged(main, branch, ({ sides: { choices } }) => choices[random(choices.length)] ?? 'draft')
  if (JSON.stringify([...seen(main)]) !== JSON.stringify([...mine ?? []]) || alone.held.file.differences(main.held.file.save()).length > 0) faults.push('looking at the merge changed the file')
  if (outcome.pieces.length > 0) main.takes(outcome.pieces.map((p) => p.edit))
  const isAbout = ({ found: { at } }: Answered, key: Place): boolean => at !== undefined && [start, alone, branch].some(({ held: { file } }) => file.clashes([{ writes: key, what: 'content' }], [{ uses: at, what: 'content' }]))
  const now = seen(main), afresh = fullyCalculated(type, main)
  for (const { at, value, isFormula } of now.values()) if (isFormula && !isNear(afresh.get(at), value)) faults.push(`${at} shows ${String(value)}, and a full calculation gives ${String(afresh.get(at))}`)
  for (const key of new Set([old, mine, its, now].flatMap((m) => [...m?.keys() ?? []]))) {
    const [b, m, d, r] = [old, mine, its, now].map((map) => map?.get(key)), spots = [m?.at, d?.at, b?.at, r?.at, ...[alone, branch].map(({ held }) => held.file.shownAt(key))], over = outcome.answers.filter((a) => spots.some((at) => covers(a, at)) || isAbout(a, key))
    const told = `${over.length === 0 ? 'nobody was told' : 'told otherwise'}, ${r?.at ?? m?.at ?? d?.at ?? key}: before ${b?.content ?? 'nothing'}, main ${m?.content ?? 'nothing'}, draft ${d?.content ?? 'nothing'}, merged ${r?.content ?? 'nothing'}`
    const isMovedAway = b === undefined && m === undefined && r === undefined && [...old ?? []].some(([was, { content }]) => content === d?.content && mine?.has(was) === false)
    if (!isMovedAway && !wantedAt(over, { b, m, d, r }).includes(r?.content)) faults.push(told)
    const isNew = [b, m, d].every((side) => side !== undefined && !isNear(side.value, r?.value)) && ![m, d].some((side) => isNear(side?.value, b?.value))
    if (r?.isFormula === true && isNew && over.length === 0) faults.push(`nobody saw what both come to, ${told}, with the results ${[b, m, d, r].map((s) => String(s?.value)).join(', ')}`)
  }
  faults.push(...otherWayRound(type, { before, ours, theirs }, outcome, now, random))
  return { faults, outcome }
}
const isQuiet = ({ answers }: Merged): boolean => answers.every((a) => a.found.sides.choices.join() === 'draft')
function otherWayRound(type: Served, { before, ours, theirs }: Pair, outcome: Merged, now: ReadonlyMap<Place, Seen>, random: Random): readonly string[] {
  if (!isQuiet(outcome)) return []
  const main = new Copy(type, before, 'ben'), branch = new Copy(type, before, 'mia')
  for (const edit of theirs) main.edits(edit)
  for (const edit of ours) branch.edits(edit)
  const turned = merged(main, branch, ({ sides: { choices } }) => choices[random(choices.length)] ?? 'draft')
  if (!isQuiet(turned)) return []
  if (turned.pieces.length > 0) main.takes(turned.pieces.map((p) => p.edit))
  const then = seen(main), contents = (all: ReadonlyMap<Place, Seen>): string => JSON.stringify([...all].map(([place, { content, value }]) => [place, content, value]))
  return contents(then) === contents(now) ? [] : [`it ends otherwise the other way round: ${JSON.stringify([...now].filter(([p, s]) => then.get(p)?.content !== s.content || then.get(p)?.value !== s.value).map(([, s]) => [s.at, s.content, s.value]))}`]
}
interface Four { readonly b: Seen | undefined; readonly m: Seen | undefined; readonly d: Seen | undefined; readonly r: Seen | undefined }
function wantedAt(over: readonly Answered[], { b, m, d, r }: Four): readonly (string | undefined)[] {
  const chose = (side: string): boolean => over.some((a) => a.choice === side)
  if (over.some((a) => /this is neither what|It does not go in|It goes too/.test(a.found.why) || (a.choice === 'draft' && a.found.why.includes('moves along') && r?.content === m?.content))) return [r?.content]
  if (d?.content === b?.content) return chose('draft') ? [m?.content, d?.content] : [m?.content]
  if (m?.content === b?.content || m?.content === d?.content) return chose('main') ? [d?.content, m?.content] : [d?.content]
  return over.some((a) => a.found.sides.choices.length > 1 || a.choice === 'main') ? [m?.content, d?.content] : []
}
export interface Fault { readonly seed: number; readonly ours: readonly RawEdit[]; readonly theirs: readonly RawEdit[]; readonly faults: readonly string[]; readonly answers: readonly string[] }
export function faultIn(type: Served, before: Uint8Array, seed: number): Fault | undefined {
  const random = randomFrom(seed * 7_919), ours = editsFrom(random), theirs = editsFrom(random), { faults, outcome } = tried(type, { before, ours, theirs }, random)
  return faults.length === 0 ? undefined : { seed, ours, theirs, faults, answers: outcome.answers.map(({ found, choice }) => `${found.shownAt}: ${found.why} [${choice} of ${found.sides.choices.join()}]`) }
}
