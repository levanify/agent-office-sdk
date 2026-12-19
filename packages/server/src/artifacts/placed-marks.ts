import { placeFrom } from '@office/core'
import { inShort } from '@office/draw'
import type { OpenFile } from './open-file.ts'

export interface Placed { readonly mark: string; readonly shown: string; readonly at: string; readonly isEmpty: boolean }
export function marksIn(file: OpenFile, places: Iterable<string>): Readonly<Record<string, string>> {
  const marks: Record<string, string> = {}, markOf = file.marks()
  for (const place of places) { const mark = markOf(placeFrom(place)); if (mark !== undefined) marks[place] = mark }
  return marks
}
export function placedIn(file: OpenFile, places: readonly string[]): Readonly<Record<string, Placed>> {
  const found: Record<string, Placed> = {}, markOf = file.marks()
  for (const text of places) {
    const place = placeFrom(text), mark = markOf(place), at = file.shownAt(place) ?? text, value = file.valueAt(at)
    if (mark !== undefined) found[text] = { mark, at, shown: inShort(value?.shown.flat().map((s) => s.trim()) ?? []), isEmpty: value?.rows.every((line) => line.every((v) => v.kind === 'missing')) === true }
  }
  return found
}
