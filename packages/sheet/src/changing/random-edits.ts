import type { RawEdit } from '@office/core'
import { columnLetters } from '../model/address.ts'
import { everyEdit } from './every-edit.data.ts'

export type Random = (most: number) => number
export function randomFrom(seed: number): Random {
  let state = seed
  return (most) => { state = (state * 48_271) % 2_147_483_647; return state % most }
}
const sheets = ['Revenue', 'Deals', 'Q1 Notes', 'Model'] as const
export function randomEdit(random: Random): RawEdit {
  const pick = <T>(list: readonly T[]): T => { const one = list[random(list.length)]; if (one === undefined) throw new Error('An empty list'); return one }
  const sheet = pick(sheets), row = (): number => 1 + random(20), letter = (): string => columnLetters(1 + random(8)), cell = (): string => `${letter()}${row()}`
  const range = (): string => { const r = row(), c = 1 + random(7); return `'${sheet}'!${columnLetters(c)}${r}:${columnLetters(c + random(3))}${r + random(4)}` }
  const value = (): string | number | null => pick<() => string | number | null>([() => random(500), () => `=${cell()}+${cell()}`, () => `=SUM(${letter()}1:${letter()}${row()})`, () => `='${pick(sheets)}'!${cell()}*2`, () => 'FY27', () => null, () => '$ in thousands', () => `=SEQUENCE(${1 + random(3)})`, () => '=SUM(AllRevenue)', () => '=RAND()'])()
  const first = row(), lines = `'${sheet}'!${first}:${first + random(3)}`, left = 1 + random(8), columns = `'${sheet}'!${columnLetters(left)}:${columnLetters(left + random(2))}`
  const said: readonly (() => RawEdit)[] = [
    () => ({ edit: 'setCells', at: `'${sheet}'!${cell()}`, values: Array.from({ length: 1 + random(3) }, () => Array.from({ length: 1 + random(3) }, value)) }),
    () => ({ edit: 'insertRows', before: `'${sheet}'!${row()}`, count: 1 + random(3) }), () => ({ edit: 'insertColumns', before: `'${sheet}'!${letter()}`, count: 1 + random(2) }),
    () => ({ edit: 'deleteRows', rows: lines }), () => ({ edit: 'deleteColumns', columns }),
    () => ({ edit: 'insertCells', range: range(), shift: pick(['down', 'right']) }), () => ({ edit: 'deleteCells', range: range(), shift: pick(['up', 'left']) }),
    () => ({ edit: 'moveCells', from: range(), to: `'${pick(sheets)}'!${cell()}`, linksMayGo: true }), () => ({ edit: 'copyCells', from: range(), to: `'${pick(sheets)}'!${cell()}`, linksMayGo: true }),
    () => ({ edit: 'fillCells', range: range(), direction: pick(['down', 'right', 'up', 'left']), linksMayGo: true }), () => ({ edit: 'clearCells', range: range(), what: pick(['content', 'formats', 'notes', 'everything']), linksMayGo: true }),
    () => ({ edit: 'mergeCells', range: range(), how: pick(['merge', 'across', 'split']), contentMayGo: true, linksMayGo: true }), () => ({ edit: 'setStyle', range: range(), font: { bold: random(2) === 0 }, numberFormat: pick(['0.0%', '#,##0', 'General']) }),
    () => ({ edit: 'sort', range: range(), headings: false, oldIsFine: true, by: [{ column: letter(), descending: random(2) === 0 }] }), () => ({ edit: 'setHidden', rows: lines, hidden: random(2) === 0 }), () => ({ edit: 'setGroup', columns, level: random(4) }),
    () => ({ edit: 'setNote', cell: `'${sheet}'!${cell()}`, text: pick(['A note', null]) }), () => ({ edit: 'addComment', at: `'${sheet}'!${cell()}`, text: 'Why?' }), () => ({ edit: 'citeSource', at: `'${sheet}'!${cell()}`, web: 'https://example.com/' }), () => ({ edit: 'citeSource', at: range(), note: 'Our estimate' }), () => ({ edit: 'removeSource', at: pick([`'${sheet}'!${cell()}`, range()]) }),
    () => { const { edit, inputs } = pick(everyEdit); return { ...pick(inputs), edit } }, () => { const { edit, inputs } = pick(everyEdit); return { ...pick(inputs), edit } },
  ]
  return pick(said)()
}
