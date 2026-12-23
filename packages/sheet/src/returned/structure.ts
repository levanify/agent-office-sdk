import { likeness, placeFrom, refuse, type Place, type Refusal } from '@office/core'
import { quotedSheet } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { rowsOf } from './sheet-lines.ts'
import type { Taking } from './taking.ts'

export interface SheetPair {
  readonly mine: SheetId
  readonly gave: SheetId
  readonly came: SheetId
}
interface Seen {
  readonly sheet: SheetReader
  readonly words: readonly string[]
}
const renamedWhen = 0.5,
  mostWords = 3_000,
  longestSpare = 25

const seenIn = (sheets: readonly SheetReader[]): readonly Seen[] =>
  sheets.map((sheet) => ({
    sheet,
    words: rowsOf(sheet)
      .flatMap((r) => [...r.words.values()])
      .filter((w) => w.length > 2)
      .slice(0, mostWords),
  }))
function sheetsThatStay(gave: readonly Seen[], came: readonly Seen[]): ReadonlyMap<SheetId, SheetId> {
  const pairs = new Map<SheetId, SheetId>(),
    named = new Map(gave.map((g) => [g.sheet.name.toLowerCase(), g.sheet.id])),
    taken = new Set<SheetId>()
  for (const { sheet } of came) {
    const same = named.get(sheet.name.toLowerCase())
    if (same !== undefined) {
      pairs.set(sheet.id, same)
      taken.add(same)
    }
  }
  for (const [at, c] of came.entries()) {
    if (pairs.has(c.sheet.id)) continue
    const free = gave
        .filter((g) => !taken.has(g.sheet.id) && g.sheet.parts.chartTab === c.sheet.parts.chartTab)
        .map((g) => ({
          id: g.sheet.id,
          like: g.words.length === 0 && c.words.length === 0 ? (gave[at] === g ? 1 : 0) : likeness(g.words, c.words),
        }))
        .sort((a, b) => b.like - a.like),
      [best] = free
    if (best !== undefined && best.like >= renamedWhen) {
      pairs.set(c.sheet.id, best.id)
      taken.add(best.id)
    }
  }
  return pairs
}
export function marginOn(taking: Taking, sheet: SheetId): readonly Place[] {
  const { links, sources, comments } = taking.mine.reader.margin
  return [
    ...new Set(
      [...links, ...sources, ...comments].flatMap(({ at }) =>
        `${at}/`.startsWith(`${sheet}/`) ? [placeFrom(at)] : [],
      ),
    ),
  ]
}
function spareName(name: string, isTaken: (name: string) => boolean): string {
  const short = name.slice(0, longestSpare),
    called = (n: number): string => (n === 1 ? short : `${short} ${n}`)
  let n = 1
  while (isTaken(called(n))) n++
  return called(n)
}
function moveReturnedChart(taking: Taking, tab: SheetReader, position: number): boolean {
  const [chart, extra] = tab.parts.drawings
  if (extra !== undefined || chart?.kind !== 'chart' || chart.name.trim() === '' || chart.chart === undefined)
    return false
  const [address, other] = taking.gave.reader.sheets.flatMap((sheet) => {
    if (sheet.parts.chartTab === true) return []
    const now = taking.came.sheetNamed(sheet.name)
    if (now === undefined || now.parts.drawings.some((d) => d.name === chart.name)) return []
    return sheet.parts.drawings.flatMap((d) =>
      d.kind === 'chart' && d.name === chart.name ? [`${quotedSheet(sheet.name)}!${d.name}`] : [],
    )
  })
  return (
    address !== undefined &&
    other === undefined &&
    taking.both([{ edit: 'moveChartToSheet', chart: address, name: tab.name, position }])
  )
}
export function matchSheets(taking: Taking): readonly SheetPair[] | Refusal<'invalid'> {
  const { mine, gave, came } = taking,
    pairs = sheetsThatStay(seenIn(gave.reader.sheets), seenIn(came.sheets)),
    left = new Set(pairs.values()),
    mineOf = new Map(gave.reader.sheets.map((s, i) => [s.id, mine.reader.sheets[i]?.id]))
  const gone = gave.reader.sheets.filter((s) => !left.has(s.id)),
    isTaken = (name: string): boolean =>
      [mine.reader, gave.reader, came].some((book) => book.sheetNamed(name) !== undefined),
    arriving = came.sheets.filter((c) => !pairs.has(c.id)).map((c) => c.name.toLowerCase())
  for (const c of came.sheets) {
    const there = pairs.get(c.id),
      was = there === undefined ? undefined : gave.reader.sheet(there)?.name,
      clash = gone.find((g) => g.name.toLowerCase() === c.name.toLowerCase())
    if (there !== undefined && gave.reader.sheet(there)?.parts.chartTab !== c.parts.chartTab)
      return refuse(
        'invalid',
        'A chart tab and a worksheet share the same name in the two versions. Rename the new tab before returning the file',
      )
    if (clash !== undefined)
      taking.both([{ edit: 'renameSheet', sheet: clash.name, name: spareName(`${clash.name} before`, isTaken) }])
    if (was !== undefined && was !== c.name && !taking.both([{ edit: 'renameSheet', sheet: was, name: c.name }]))
      taking.note(`The sheet "${was}" is called "${c.name}" in the file. It kept its name here`)
  }
  for (const [at, tab] of came.sheets.entries()) {
    if (pairs.has(tab.id)) continue
    const { name } = tab,
      position = Math.min(at + 1, mine.reader.sheets.length + 1)
    if (tab.parts.chartTab === true) {
      if (!moveReturnedChart(taking, tab, position))
        return refuse(
          'invalid',
          `The chart on "${name}" cannot be matched to a single movable chart. Open the workbook as a separate file to keep the chart tab`,
        )
    } else if (!taking.both([{ edit: 'addSheet', name, position }]))
      taking.note(`The new sheet "${name}" could not be added`)
  }
  for (const { id } of gone) {
    const name = gave.reader.sheet(id)?.name,
      there = mineOf.get(id),
      [first, ...more] = there === undefined ? [] : marginOn(taking, there)
    if (name === undefined) continue
    if (first !== undefined)
      taking.ask(
        first,
        `The sheet "${name}" is not in the file any more. ${more.length + 1} linked numbers, sources or comments are on it`,
      )
    if (!taking.both([{ edit: 'deleteSheet', sheet: name }]))
      taking.note(`The sheet "${name}" is not in the file any more. It stays here, as it could not be deleted`)
  }
  for (const [at, { name }] of came.sheets.entries())
    if (mine.reader.sheets[at]?.name !== name && mine.reader.sheetNamed(name) !== undefined)
      taking.both([{ edit: 'moveSheet', sheet: name, position: at + 1 }])
  return came.sheets.flatMap((c): readonly SheetPair[] => {
    const was = pairs.get(c.id),
      fresh = was === undefined && arriving.includes(c.name.toLowerCase()),
      gaveHere = fresh ? gave.reader.sheetNamed(c.name)?.id : was,
      here = fresh ? mine.reader.sheetNamed(c.name)?.id : was === undefined ? undefined : mineOf.get(was)
    return gaveHere === undefined || here === undefined ? [] : [{ mine: here, gave: gaveHere, came: c.id }]
  })
}
