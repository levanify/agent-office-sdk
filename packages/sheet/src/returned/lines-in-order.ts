import { longestRun, type Pairing, type RawEdit } from '@office/core'
import { columnLetters, quotedSheet, writeBox, type Box } from '../model/address.ts'

export type Way = 'rows' | 'columns'
export interface Where { readonly sheet: string; readonly way: Way; readonly across: number }
export interface Step { readonly edits: readonly RawEdit[]; readonly otherwise?: readonly RawEdit[] }

const named = ({ sheet, way }: Where, from: number, to = from): string => `${quotedSheet(sheet)}!${way === 'rows' ? `${from}:${to}` : `${columnLetters(from)}:${columnLetters(to)}`}`
const boxOf = ({ way, across }: Where, at: number): Box => (way === 'rows' ? { fromRow: at, toRow: at, fromColumn: 1, toColumn: across } : { fromRow: 1, toRow: across, fromColumn: at, toColumn: at })
const insert = (where: Where, before: number, count: number): RawEdit => ({ edit: where.way === 'rows' ? 'insertRows' : 'insertColumns', before: named(where, before), count })
const remove = (where: Where, from: number, to = from): RawEdit => (where.way === 'rows' ? { edit: 'deleteRows', rows: named(where, from, to) } : { edit: 'deleteColumns', columns: named(where, from, to) })

export function runsIn(sorted: readonly number[]): readonly { readonly from: number; readonly to: number }[] {
  const runs: { readonly from: number; readonly to: number }[] = []
  for (const n of sorted) { const last = runs.at(-1); if (last !== undefined && last.to === n - 1) runs[runs.length - 1] = { from: last.from, to: n }; else runs.push({ from: n, to: n }) }
  return runs
}
export function* stepsFor(where: Where, { oldOf, gone }: Pairing, howMany: number): Generator<Step> {
  for (const run of [...runsIn([...gone].sort((a, b) => a - b))].reverse()) yield { edits: [remove(where, run.from + 1, run.to + 1)] }
  const left = new Set(gone), wanted = oldOf.filter((i) => i !== undefined), stays = longestRun(wanted)
  let now: readonly number[] = Array.from({ length: howMany }, (_, i) => i).filter((i) => !left.has(i))
  for (const [n, old] of wanted.entries()) {
    const from = now.indexOf(old), others = now.filter((i) => i !== old), before = wanted[n - 1], at = before === undefined ? 0 : others.indexOf(before) + 1
    if (stays.has(n) || from === at) continue
    const target = at > from ? at + 2 : at + 1, source = at > from ? from + 1 : from + 2, cells = `${quotedSheet(where.sheet)}!${writeBox(boxOf(where, source))}`, to = `${quotedSheet(where.sheet)}!${where.way === 'rows' ? `A${target}` : `${columnLetters(target)}1`}`
    yield { edits: [insert(where, target, 1)] }
    yield { edits: [{ edit: 'moveCells', from: cells, to, linksMayGo: true }], otherwise: [] }
    yield { edits: [remove(where, source)] }
    now = [...others.slice(0, at), old, ...others.slice(at)]
  }
  for (const run of runsIn(oldOf.flatMap((i, j) => (i === undefined ? [j + 1] : [])))) yield { edits: [insert(where, run.from, run.to - run.from + 1)] }
}
export const movesIn = ({ oldOf }: Pairing): number => { const wanted = oldOf.filter((i) => i !== undefined); return wanted.length - longestRun(wanted).size }
