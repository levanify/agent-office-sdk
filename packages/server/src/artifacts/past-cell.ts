import { isRefusal, refuse, type CellReply, type Place, type Refusal } from '@office/core'
import type { Paper } from './file-tasks.ts'
import { unpacked } from './held.ts'
import type { OpenFile, Served } from './open-file.ts'
import type { Happened } from './served-type.ts'

export interface CellWindow {
  readonly of: Paper
  readonly place: string
  readonly steps: readonly { readonly revision: number; readonly recorded: Uint8Array; readonly moved?: Happened }[]
  readonly limit: number
  readonly hidden?: readonly { readonly revision: number; readonly links: readonly string[] }[]
  readonly now: string
}
type Value = Pick<CellReply, 'state' | 'value' | 'formula' | 'lastKnown' | 'error' | 'shown'>
interface Observation {
  readonly place: string
  readonly value: Value
}
interface ValueEdit {
  readonly revision: number
  readonly place: string
  readonly before?: Value
  readonly after: Value
}
export interface CellPage {
  readonly changes: readonly ValueEdit[]
  readonly next?: string
  readonly linked: readonly number[]
}

function observe(file: OpenFile, place: string): Observation | undefined {
  const part = file.read({ what: 'content', place, limit: 1, after: undefined, role: 'editor' })
  if (isRefusal(part) || part.next !== undefined) return undefined
  const [row] = part.cells ?? [],
    cell = row?.[0]
  if (row?.length !== 1 || !cell || part.range === undefined) return undefined
  const { state, value, formula, lastKnown, error, shown } = cell
  return { place: part.range, value: { state, value, formula, lastKnown, error, shown } }
}
function changed(a: Value, b: Value): boolean {
  return (
    a.state !== b.state ||
    a.value !== b.value ||
    a.formula !== b.formula ||
    a.error !== b.error ||
    a.lastKnown !== b.lastKnown
  )
}
function start(type: Served, of: Paper): OpenFile {
  const file = type.open(of.snapshot)
  for (const record of of.changes) file.replay(unpacked(record))
  return file
}
function trace(type: Served, { of, steps, place, hidden }: CellWindow) {
  const linked: number[] = []
  const file = start(type, of)
  if (!hidden && file.links().length > 0) linked.push(of.revision)
  for (const step of steps.toReversed()) {
    file.replay(unpacked(step.recorded))
    if (!hidden && file.links().length > 0) linked.push(step.revision)
  }
  const places = new Map<number, Place>()
  let coordinate = file.placeOf(place)
  if (coordinate === undefined) return { places, linked }
  places.set(of.revision + steps.length, coordinate)
  for (const step of steps) {
    if (step.moved) coordinate = type.trail([step.moved], 'back')(coordinate, 0).at
    if (coordinate === undefined) break
    places.set(step.revision - 1, coordinate)
  }
  return { places, linked }
}
export function pastCell(type: Served, window: CellWindow): CellPage | Refusal {
  const { of, steps, limit, hidden, now } = window
  const { places, linked } = trace(type, window)
  if (linked.length > 0) return { changes: [], linked }
  const file = start(type, of)
  const lost = new Map(hidden?.map((entry) => [entry.revision, entry.links]))
  function read(revision: number): Observation | undefined {
    const coordinate = places.get(revision)
    const address = coordinate === undefined ? undefined : file.shownAt(coordinate)
    if (address === undefined) return undefined
    const ids = lost.get(revision)
    return observe(ids !== undefined && ids.length > 0 ? file.without(new Set(ids), now) : file, address)
  }
  const observations = new Map<number, Observation | undefined>()
  observations.set(of.revision, read(of.revision))
  for (const step of steps.toReversed()) {
    file.replay(unpacked(step.recorded))
    observations.set(step.revision, read(step.revision))
  }
  let after = observations.get(of.revision + steps.length)
  if (!after) return refuse('invalid', 'Choose a single workbook cell, such as Sheet1!B2')
  const changes: ValueEdit[] = []
  for (const step of steps) {
    const before = observations.get(step.revision - 1)
    if (!before || changed(before.value, after.value))
      changes.push({
        revision: step.revision,
        place: after.place,
        ...(before ? { before: before.value } : {}),
        after: after.value,
      })
    if (!before) return { changes, linked }
    if (changes.length === limit || step === steps.at(-1))
      return { changes, linked, next: JSON.stringify([step.revision - 1, before.place]) }
    after = before
  }
  return { changes, linked }
}
