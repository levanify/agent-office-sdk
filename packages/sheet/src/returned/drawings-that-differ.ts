import { Schema } from 'effect'
import { KeptXml } from '@office/core'
import { readXml, type Element } from '@office/ooxml'
import { shownReferences, storedReferences } from '../calculator/chart-cells.ts'
import { same } from '../changing/same.ts'
import { Step, type Swap } from '../changing/step.ts'
import { Drawing, type Anchor } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Compared } from './cells-that-differ.ts'
import { trioOf } from './parts-that-differ.ts'
import type { SheetPair } from './structure.ts'
import { meaningOf } from './xml-meaning.ts'
import type { Taking } from './taking.ts'

const nearEnough = 19_050
const noise: ReadonlySet<string> = new Set([
  'extLst',
  'ext',
  'AlternateContent',
  'numCache',
  'strCache',
  'multiLvlStrCache',
  'numLit',
  'strLit',
  'printSettings',
  'style',
  'lang',
  'date1904',
  'roundedCorners',
  'endParaRPr',
  'from',
  'to',
  'pos',
  'off',
  'memory',
  'externalData',
])
const ofTheProgram: ReadonlySet<string> = new Set([
  'lang',
  'altLang',
  'dirty',
  'err',
  'macro',
  'editAs',
  'mc:Ignorable',
  'smtClean',
])
const meaning = (e: Element): unknown =>
  meaningOf(e, {
    elements: noise,
    attributes: (name, of) => name.startsWith('r:') || ofTheProgram.has(name) || (name === 'id' && of === 'xdr:cNvPr'),
  })
const said = (text: KeptXml | undefined): string => (text === undefined ? '' : JSON.stringify(meaning(readXml(text))))
interface Placed {
  readonly row: number
  readonly column: number
  readonly right: number
  readonly down: number
}
interface PlacedAnchor {
  readonly from: Placed
  readonly to: Placed | undefined
  readonly width: number
  readonly height: number
  readonly follows: Anchor['follows']
}
function placed({ from, to, width, height, follows }: Anchor, sheet: SheetReader): PlacedAnchor {
  const corner = (c: Anchor['from']): Placed => ({
    row: sheet.rows.positionOf(c.row) ?? 0,
    column: sheet.columns.positionOf(c.column) ?? 0,
    right: c.right,
    down: c.down,
  })
  return {
    from: corner(from),
    to: to === undefined ? undefined : corner(to),
    width: width ?? 0,
    height: height ?? 0,
    follows,
  }
}
const near = (a: number, b: number): boolean => Math.abs(a - b) <= nearEnough,
  isAt = (a: Placed, b: Placed): boolean =>
    a.row === b.row && a.column === b.column && near(a.right, b.right) && near(a.down, b.down)
const samePlace = (a: PlacedAnchor, b: PlacedAnchor): boolean =>
  a.follows === b.follows &&
  isAt(a.from, b.from) &&
  (a.to === undefined ? b.to === undefined : b.to !== undefined && isAt(a.to, b.to)) &&
  near(a.width, b.width) &&
  near(a.height, b.height)

function paired(old: readonly Drawing[], now: readonly Drawing[]): ReadonlyMap<Drawing, Drawing> {
  const oldOf = new Map<Drawing, Drawing>(),
    used = new Set<Drawing>()
  for (const key of [
    (d: Drawing) => `${d.kind} ${d.name} ${d.anchor.from.row} ${d.anchor.from.column}`,
    (d: Drawing) => `${d.kind} ${d.name}`,
    (d: Drawing) => `${d.kind} ${said(d.chart)}${said(d.kept)}`,
  ]) {
    const waiting = Map.groupBy(
      old.filter((d) => !used.has(d)),
      key,
    )
    for (const d of now) {
      const was = oldOf.has(d) ? undefined : waiting.get(key(d))?.shift()
      if (was !== undefined) {
        oldOf.set(d, was)
        used.add(was)
      }
    }
  }
  return oldOf
}
export function takeDrawings(taking: Taking, pair: SheetPair, { fromGave, fromCame }: Compared): void {
  const all = trioOf(taking, pair)
  if (all === undefined) return
  const { mine, gave, came } = all,
    books = { mine: taking.mine.reader, gave: taking.gave.reader, came: taking.came },
    gaveOf = paired(gave.parts.drawings, came.parts.drawings),
    mineOf = paired(mine.parts.drawings, gave.parts.drawings),
    stays = new Set(gaveOf.values()),
    swaps: Swap<Drawing>[] = []
  const shown = (book: WorkbookReader, text: KeptXml | undefined): KeptXml | undefined =>
      text === undefined ? undefined : Schema.decodeUnknownSync(KeptXml)(shownReferences(text, book)),
    taken = (text: KeptXml | undefined): KeptXml | undefined => {
      const its = shown(books.came, text)
      return its === undefined ? undefined : Schema.decodeUnknownSync(KeptXml)(storedReferences(its, books.mine))
    }
  const leftOut = (what: string, d: Drawing): void =>
    taking.note(`${what} on "${mine.name}"${d.name === '' ? '' : `, "${d.name}",`} was not taken over. Change it here`)
  for (const g of gave.parts.drawings) {
    const here = mineOf.get(g)
    if (!stays.has(g) && here !== undefined) swaps.push({ from: here })
  }
  for (const c of came.parts.drawings) {
    const was = gaveOf.get(c),
      here = was === undefined ? undefined : mineOf.get(was),
      anchor = fromCame.value(came.id, c.anchor)
    if (was === undefined || here === undefined) {
      if (c.kind === 'picture' || (c.kind === 'kept' && (c.part !== undefined || /\sr:\w+="/.test(c.kept ?? '')))) {
        leftOut(c.kind === 'picture' ? 'A new picture' : 'A new shape', c)
        continue
      }
      swaps.push({
        to: Schema.decodeUnknownSync(Drawing)({
          id: `g_${taking.ids.next()}`,
          anchor,
          kind: c.kind,
          name: c.name,
          ...(c.about === undefined ? {} : { about: c.about }),
          ...(c.kind === 'kept' ? { kept: c.kept } : { chart: taken(c.chart) }),
        }),
      })
      continue
    }
    const moved = !samePlace(placed(was.anchor, gave), placed(c.anchor, came)),
      redrawn = c.kind === 'chart' && said(shown(books.gave, was.chart)) !== said(shown(books.came, c.chart)),
      reshaped = c.kind !== 'chart' && said(was.kept) !== said(c.kept)
    if (c.kind === 'chart' && was.overlay !== undefined && said(was.overlay) !== said(c.overlay))
      leftOut('What was drawn on a chart', c)
    if (c.kind === 'picture' && reshaped) leftOut('A change to a picture', c)
    const from = { ...here, anchor: fromGave.value(gave.id, was.anchor), name: was.name, about: was.about },
      to = {
        ...here,
        anchor: moved ? anchor : from.anchor,
        name: c.name,
        about: c.about,
        ...(redrawn ? { chart: taken(c.chart) } : {}),
        ...(c.kind === 'kept' && reshaped && c.part === undefined ? { kept: c.kept } : {}),
      }
    if (c.kind === 'kept' && reshaped && c.part !== undefined) leftOut('A change to a drawing', c)
    if (!same(from, to))
      swaps.push({
        from: Schema.decodeUnknownSync(Drawing)(withoutNothing(from)),
        to: Schema.decodeUnknownSync(Drawing)(withoutNothing(to)),
      })
  }
  if (swaps.length > 0)
    taking.steps(
      [Schema.decodeUnknownSync(Step)({ do: 'drawings', sheet: mine.id, items: swaps })],
      `On "${mine.name}", a change of charts and shapes`,
    )
}
const withoutNothing = (item: object): Readonly<Record<string, unknown>> =>
  Object.fromEntries(Object.entries(item).filter(([, value]) => value !== undefined))
