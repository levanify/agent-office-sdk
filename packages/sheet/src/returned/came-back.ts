import {
  isRefusal,
  OpenArtifact,
  refuse,
  type ArtifactType,
  type CameBack,
  type Refusal,
  type Returning,
} from '@office/core'
import { BrokenXml, NotAnOfficeFile, OfficePackage } from '@office/ooxml'
import { readWorkbook } from '../file/read-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import type { SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { takeBook } from './book-that-differs.ts'
import { takeCells, type Compared } from './cells-that-differ.ts'
import { takeComments } from './comments-that-differ.ts'
import { Crossing } from './crossing.ts'
import { takeDrawings } from './drawings-that-differ.ts'
import { matchLines } from './line-pairs.ts'
import { Looks } from './looks-that-differ.ts'
import { takeParts, type Automatic } from './parts-that-differ.ts'
import { takePivots } from './pivots-that-differ.ts'
import { takeResults } from './results-from-excel.ts'
import { matchSheets, type SheetPair } from './structure.ts'
import { Taking } from './taking.ts'

type SheetType = ArtifactType<string, WorkbookReader, Workbook>
function opened(bytes: Uint8Array, name: string): Workbook | Refusal {
  try {
    return readWorkbook(bytes, { title: name.replace(/\.[^.]+$/, ''), zone: 'UTC' }).book
  } catch (problem) {
    if (problem instanceof NotAnOfficeFile) return refuse('invalid', problem.message)
    if (problem instanceof BrokenXml)
      return refuse('invalid', `${name} is damaged, so we cannot read it. ${problem.message}`)
    throw problem
  }
}
function automaticHeights(bytes: Uint8Array): Automatic {
  const parts = OfficePackage.open(bytes)
  return (sheet: SheetReader) => {
    const text = sheet.part === undefined ? '' : (parts.text(sheet.part) ?? ''),
      rows = new Set<number>()
    let at = 0
    for (const [tag] of text.matchAll(/<(?:\w+:)?row(?=[\s/>])[^>]*>/g)) {
      at = Number(/\sr=["'](\d+)["']/.exec(tag)?.[1] ?? at + 1)
      if (/\sht=/.test(tag) && !/\scustomHeight=["'](?:1|true)["']/.test(tag)) rows.add(at)
    }
    return rows
  }
}
function booksOf(from: WorkbookReader, to: WorkbookReader): ReadonlyMap<string, string> {
  const named = new Map(to.outside.map((o) => [o.name.toLowerCase(), String(o.number)]))
  const unsaid = to.outside
    .filter((o) => !from.outside.some((f) => f.number === o.number))
    .map((o) => [String(o.number), String(o.number)] as const)
  return new Map([
    ...unsaid,
    ...from.outside.flatMap((o) => {
      const there = named.get(o.name.toLowerCase())
      return there === undefined ? [] : [[String(o.number), there] as const]
    }),
  ])
}
const crossingFrom = (
  book: WorkbookReader,
  taking: Taking,
  pairs: readonly SheetPair[],
  which: 'gave' | 'came',
): Crossing =>
  new Crossing(
    book,
    taking.mine.reader,
    new Map(pairs.map((p): readonly [SheetId, SheetId] => [p[which], p.mine])),
    booksOf(book, taking.mine.reader),
  )

export const cameBackTo =
  (type: SheetType) =>
  (how: Returning): CameBack | Refusal => {
    if (how.gave.length === how.came.length && how.gave.every((byte, i) => byte === how.came[i]))
      return { edits: [], asks: [], twins: [], notes: [] }
    const before = opened(how.gave, how.name),
      came = opened(how.came, how.name)
    if (isRefusal(before)) return before
    if (isRefusal(came)) return came
    const given = automaticHeights(how.gave),
      taking = new Taking(new OpenArtifact(type, how.mine), new OpenArtifact(type, saveSnapshot(before)), came, how),
      pairs = matchSheets(taking)
    if (isRefusal(pairs)) return pairs
    for (const pair of pairs) matchLines(taking, pair)
    const { mine, gave } = taking,
      compared: Compared = {
        fromGave: crossingFrom(gave.reader, taking, pairs, 'gave'),
        fromCame: crossingFrom(came, taking, pairs, 'came'),
        looks: new Looks(gave.reader, came),
      },
      left = new Map(pairs.map((p) => [p, takePivots(taking, p)]))
    const automatic = automaticHeights(how.came)
    for (const pair of pairs) takeCells(taking, pair, compared, left.get(pair) ?? [])
    for (const pair of pairs) {
      takeParts(taking, pair, compared, (sheet) => (sheet === came.sheet(pair.came) ? automatic(sheet) : given(sheet)))
      takeDrawings(taking, pair, compared)
    }
    takeBook(taking, pairs, compared)
    takeComments(taking, mine.reader, gave.reader, pairs, compared.fromCame)
    takeResults(taking, pairs)
    return taking.told
  }
