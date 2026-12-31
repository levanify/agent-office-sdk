import { Schema } from 'effect'
import { UserText, type Place, type Recorded } from '@office/core'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { placeOfCell } from '../model/place.ts'
import { atNine, calculated, contextOf, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { trailOf, wentIn, type Happened } from './went.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

const rows = 9,
  columns = 5
function numbers(seed: number): (below: number) => number {
  let state = (seed * 2_654_435_761) >>> 0
  return (below) => {
    state = (Math.imul(state ^ (state >>> 15), 2_246_822_519) + 0x9e3779b9) >>> 0
    return Math.floor(((state ^ (state >>> 13)) / 4_294_967_296) * 1_000_003) % below
  }
}
const letter = (n: number): string => String.fromCharCode(64 + n)
function aNumberPerCell(): OpenSheet {
  const cells = Object.fromEntries(
    Array.from({ length: rows * columns }, (_, i) => [
      `${letter((i % columns) + 1)}${Math.floor(i / columns) + 1}`,
      i % columns === 0 ? ((i * 37) % 101) + 1_000 : i + 1,
    ]),
  )
  return openSheet(calculated(writtenWorkbook({ sheets: { One: cells, Two: { A1: 9_999 } } })))
}
function placesOf(file: OpenSheet): ReadonlyMap<number, Place> {
  return new Map(
    file.reader.sheets.flatMap((sheet) =>
      [...sheet.filledRows].flatMap(([row, line]) =>
        [...line].flatMap(([column, { typed }]) =>
          typeof typed === 'number' ? [[typed, placeOfCell(sheet.id, row, column)] as const] : [],
        ),
      ),
    ),
  )
}
interface Done {
  readonly id: string
  readonly recorded: Recorded
  readonly undoes: string | undefined
}
export interface Walked {
  readonly moved: number
  readonly wrong: readonly string[]
  readonly steps: readonly string[]
}
export function chainOfMoves(seed: number, count: number): Walked {
  const file = aNumberPerCell(),
    pick = numbers(seed),
    steps: string[] = [],
    wrong: string[] = [],
    history: Done[] = [],
    happened: Happened[] = [],
    open: Done[] = []
  const links = [...placesOf(file)].map(([number, place]) => ({ number, place, since: 0 }))
  let moved = 0
  const box = (): string => {
    const top = pick(rows) + 1,
      left = pick(columns) + 1
    return `One!${letter(left)}${top}:${letter(Math.min(left + pick(3), columns + 3))}${top + pick(3)}`
  }
  const edits = (): { readonly edit: string; readonly [field: string]: unknown } => {
    const at = letter(pick(columns) + 1)
    switch (pick(8)) {
      case 0:
      case 1: {
        const top = pick(rows - 2) + 1,
          left = pick(columns - 1) + 1
        return {
          edit: 'sort',
          range: `One!${letter(left)}${top}:${letter(columns - pick(Math.max(1, columns - left)))}${top + 2 + pick(5)}`,
          by: [{ column: letter(left), descending: pick(2) === 0 }],
          headings: false,
        }
      }
      case 2:
      case 3:
        return {
          edit: 'moveCells',
          from: box(),
          to: `${pick(4) === 0 ? 'Two' : 'One'}!${letter(pick(columns + 2) + 1)}${pick(rows + 3) + 1}`,
        }
      case 4:
        return { edit: 'insertCells', range: box(), shift: pick(2) === 0 ? 'down' : 'right' }
      case 5:
        return { edit: 'deleteCells', range: box(), shift: pick(2) === 0 ? 'up' : 'left' }
      case 6:
        return pick(2) === 0
          ? { edit: 'insertRows', before: `One!${pick(rows) + 1}`, count: pick(2) + 1 }
          : { edit: 'insertColumns', before: `One!${at}:${at}`, count: 1 }
      default: {
        const row = pick(rows) + 1
        return { edit: 'deleteRows', rows: `One!${row}:${row}` }
      }
    }
  }
  for (let n = 1; n <= count; n++) {
    const back = pick(3) === 0 ? open.at(-1) : undefined,
      edit = edits(),
      recorded =
        back === undefined
          ? file.request([edit], contextOf('u_1', `s${n}_`), atNine)
          : file.accept(back.recorded.undo, atNine, {}, 'undo')
    if ('refusal' in recorded) continue
    const done: Done = { id: `h_${n}`, recorded, undoes: back?.id },
      ways = wentIn(recorded)
    steps.push(back === undefined ? JSON.stringify(edit) : `undo of ${back.id}`)
    if (back !== undefined) open.pop()
    if (back?.undoes !== undefined || back === undefined || pick(3) === 0) open.push(done)
    history.push(done)
    if (ways !== undefined)
      happened.push({ id: done.id, revision: history.length, undoes: back === undefined ? [] : [back.id], ways })
    const now = placesOf(file),
      trail = trailOf(happened)
    for (const { number, place, since } of links) {
      const { at } = trail(place, since),
        real = now.get(number),
        found = at !== undefined && file.reader.addressOf(readUserText(at)) !== undefined ? at : undefined
      if (real !== place) moved++
      if (found !== real)
        wrong.push(
          `step ${steps.length}: ${number} stands at ${real ?? 'no place'}, and the trail says ${found ?? 'no place'}`,
        )
    }
    if (wrong.length > 0) return { moved, wrong, steps }
    if (pick(4) === 0) {
      const any = [...now][pick(now.size)]
      if (any !== undefined) links.push({ number: any[0], place: any[1], since: history.length })
    }
  }
  return { moved, wrong, steps }
}
