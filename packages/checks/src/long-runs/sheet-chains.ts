import { isRefusal, type RawEdit, type Recorded, type StoredEdit } from '@office/core'
import { leaveAsOffice } from '@office/sheet'
import {
  atNine,
  contextOf,
  copyOf,
  openSheet,
  type OpenSheet,
} from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { randomEdit, type Random } from '../../../sheet/src/changing/random-edits.ts'
import { lostElsewhere, newOverlaps, unsaidWrites } from '../../../sheet/src/changing/really-written.ts'
import { stateText } from '../../../sheet/src/changing/state-text.ts'
import {
  lostColumns,
  orderIsTheirs,
  plainView,
  savedAndAgain,
  structureEdit,
} from '../../../sheet/src/changing/structure-edits.ts'
import { faultsIn, sameFile, written } from '../../../sheet/src/file/made-file.ts'
import { layoutIn, layoutOf, type SheetLayout } from '../../../sheet/src/model/meaning.ts'
import type { Turns } from './turns.ts'

export interface SheetRan {
  readonly made: number
  readonly refused: number
  readonly apart?: number
  readonly wrong: string | undefined
}
export interface SheetStart {
  readonly bytes: Uint8Array
  readonly faults?: readonly string[]
}
interface Step {
  readonly undo: readonly StoredEdit[]
  readonly before: string
}
export const wholeNumbers =
  (factor: number) =>
  (seed: number): (() => number) => {
    let state = (seed * factor) % 2_147_483_647
    return () => {
      state = (state * 48_271) % 2_147_483_647
      return state
    }
  }
const randomOver =
  ({ next }: Turns): Random =>
  (most) =>
    next() % most
const text = (value: unknown): string => JSON.stringify([value])
export function firstDifference(a: string, b: string): string {
  let at = 0
  while (at < a.length && a[at] === b[at]) at++
  return `${a.slice(Math.max(0, at - 160), at + 160)}\n  became\n${b.slice(Math.max(0, at - 160), at + 160)}`
}
const layoutText = ({ blocks, labels, kinds, units }: SheetLayout): string =>
  text([blocks, labels, [...units], [...kinds].filter(([, kind]) => kind !== 'blank').sort(([a], [b]) => a - b)])
const layouts = (file: OpenSheet, how: typeof layoutOf): string =>
  text(file.reader.sheets.map((sheet) => layoutText(how(file.reader, sheet))))
const whole = (file: OpenSheet): string => stateText(file.reader),
  undone = (file: OpenSheet): string => stateText(file.reader, file.reader.calculation.loops ? 'none' : 'trusted')
const copied = (fault: string): string => fault.replace(/\d+(?=\.(?:xml|rels))/g, '')
function savedWrong(file: OpenSheet, known: ReadonlySet<string>): string | undefined {
  const notSaved = isRefusal(leaveAsOffice(file.reader, 'full', '2026-12-19T00:00:00Z'))
  const faults = faultsIn(written(file.reader).bytes).filter(
      (fault) => !known.has(copied(fault)) && !(notSaved && fault.includes('worksheet/scenarios/scenario')),
    ),
    lost = lostColumns(file.reader)
  if (faults.length > 0) return `The saved file has faults: ${faults.slice(0, 3).join('. ')}`
  return lost.length > 0 ? `A table lost its heading: ${lost.join(', ')}` : undefined
}
function openedWrong(file: OpenSheet): string | undefined {
  const views = savedAndAgain(file),
    here = text(views.saved),
    again = text(views.again)
  return again === here ? undefined : `Saved and opened again, it is different: ${firstDifference(here, again)}`
}

export function runUndoChain(turns: Turns, length: number, start: SheetStart): SheetRan {
  const random = randomOver(turns),
    file = openSheet(start.bytes),
    copy = openSheet(start.bytes),
    known = new Set(start.faults?.map(copied)),
    steps: Step[] = [],
    first = undone(file)
  let made = 0,
    refused = 0
  const takeBack = (): string | undefined => {
    const last = steps.pop()
    if (last === undefined) return undefined
    const back = file.accept(last.undo, atNine, {}, 'undo')
    if ('refusal' in back) return `An undo was refused: ${back.refusal.message}`
    copy.replay(back)
    if (undone(file) !== last.before) return `Undo gave something else: ${firstDifference(last.before, undone(file))}`
    if (whole(copy) !== whole(file))
      return `After an undo another copy is different: ${firstDifference(whole(file), whole(copy))}`
    return layouts(file, layoutIn) === layouts(file, layoutOf)
      ? undefined
      : 'After an undo the kept layout is not the one that a fresh look gives'
  }
  const wrong = (why: string): SheetRan => ({ made, refused, wrong: why })
  for (const step of turns.steps(length)) {
    if (random(5) === 0) {
      turns.say('undo')
      const why = takeBack()
      if (why !== undefined) return wrong(why)
      continue
    }
    const before = undone(file),
      now = whole(file),
      edits = Array.from({ length: 1 + (random(3) === 0 ? 1 + random(2) : 0) }, () => randomEdit(random))
    turns.say(text(edits))
    const recorded = file.request(edits, contextOf('u_1', `s${step}x`), atNine)
    if ('refusal' in recorded) {
      refused++
      if (whole(file) !== now) return wrong(`A refused edit changed the file: ${firstDifference(now, whole(file))}`)
      continue
    }
    made++
    const then = whole(file)
    file.takeBack(recorded)
    if (whole(file) !== now) return wrong(`Taken back, it is something else: ${firstDifference(now, whole(file))}`)
    file.replay(recorded)
    if (whole(file) !== then) return wrong(`Done again, it is something else: ${firstDifference(then, whole(file))}`)
    steps.push({ undo: recorded.undo, before })
    copy.replay(recorded)
    if (whole(copy) !== whole(file))
      return wrong(`Another copy is different: ${firstDifference(whole(file), whole(copy))}`)
    if (stateText(copyOf(file.reader)) !== whole(file)) return wrong('A snapshot opens as something else')
    if (layouts(file, layoutIn) !== layouts(file, layoutOf))
      return wrong('The kept layout is not the one that a fresh look gives')
    const why = savedWrong(file, known)
    if (why !== undefined) return wrong(why)
  }
  while (steps.length > 0) {
    const why = takeBack()
    if (why !== undefined) return wrong(why)
  }
  if (undone(file) !== first || undone(copy) !== first)
    return wrong('After all undos it is not the file from the start')
  return { made, refused, wrong: undefined }
}

const asked = (file: OpenSheet, edit: RawEdit, author: string, step: number): Recorded | undefined => {
  const done = file.request([edit], contextOf(author, `${author.replace('_', '')}s${step}x`), atNine)
  return 'refusal' in done ? undefined : done
}
export function runStructureChain(turns: Turns, length: number, start: SheetStart): SheetRan {
  const random = randomOver(turns),
    file = openSheet(start.bytes),
    known = new Set(start.faults?.map(copied))
  let made = 0,
    refused = 0
  const wrong = (why: string): SheetRan => ({ made, refused, wrong: why })
  for (const step of turns.steps(length)) {
    const bytes = file.save(),
      before = openSheet(bytes),
      edit = structureEdit(random, file.reader)
    turns.say(text(edit))
    const change = asked(file, edit, 'u_1', step)
    if (change === undefined) {
      refused++
      if (!sameFile(file.save(), bytes)) return wrong('A refused edit changed the file')
      continue
    }
    made++
    const happened = { edit, change, before, after: file },
      unsaid = [...unsaidWrites(happened), ...lostElsewhere(happened)],
      overlaps = newOverlaps(happened)
    const why =
      savedWrong(file, known) ??
      openedWrong(file) ??
      (unsaid.length > 0 ? `The edit does not say all that it writes: ${unsaid.slice(0, 5).join(', ')}` : undefined) ??
      (overlaps.length > 0 ? `Two things share cells: ${overlaps.join(', ')}` : undefined)
    if (why !== undefined) return wrong(why)
  }
  return { made, refused, wrong: undefined }
}

export function runTwoOnASheet(turns: Turns, length: number, start: SheetStart): SheetRan {
  const random = randomOver(turns),
    file = openSheet(start.bytes)
  let made = 0,
    refused = 0,
    apart = 0
  for (const step of turns.steps(length)) {
    const bytes = file.save(),
      one = structureEdit(random, file.reader),
      other = structureEdit(random, file.reader)
    turns.say(text([one, other]))
    const first = asked(openSheet(bytes), one, 'u_1', step),
      second = asked(openSheet(bytes), other, 'u_2', step)
    if (first === undefined) {
      refused++
      continue
    }
    made++
    if ('refusal' in file.accept(first.edits, atNine))
      return { made, refused, wrong: 'An edit that was accepted is refused on a copy' }
    if (second === undefined || orderIsTheirs(one, other) || openSheet(bytes).clashes(first.touched, second.touched))
      continue
    apart++
    const [here = '', there = ''] = [
      [first, second],
      [second, first],
    ].map((order) => {
      const copy = openSheet(bytes)
      return order.some((change) => 'refusal' in copy.accept(change.edits, atNine))
        ? 'refused'
        : text(plainView(copy.reader, 'both orders'))
    })
    if (here !== 'refused' && there !== 'refused' && here !== there)
      return { made, refused, apart, wrong: `Two orders end in two files: ${firstDifference(here, there)}` }
  }
  return { made, refused, apart, wrong: undefined }
}
