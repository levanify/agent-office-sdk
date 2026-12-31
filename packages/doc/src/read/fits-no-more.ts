import { Result } from 'effect'
import { readAs } from '@office/core'
import type { Recorded } from '@office/core'
import type { FontBook } from '@office/draw'
import { child, elementsOf } from '@office/ooxml'
import { picturesOf } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { rowsOf } from '../model/flow.ts'
import { readBlockId, type BlockId } from '../model/ids.ts'
import { Steps, type Step } from '../model/steps.ts'
import { documentPages, type DocumentPages } from '../layout/document-pages.ts'
import type { PlacedStrip } from '../layout/strips.ts'
import { beforeIt } from './seen-changes.ts'

export interface TooBig {
  readonly place: string
  readonly error: string
}
interface Found {
  readonly at: string
  readonly block: BlockId
  readonly error: string
}
const little = 1
const wider = 'Wider than the page',
  cutOff = 'Cut off at the edge of the page',
  tooMuchText = 'Text does not fit its height'

const isExact = (doc: DocReader, table: BlockId, row: number): boolean => {
  const own = doc.find(table),
    at = own === undefined ? undefined : rowsOf(own)[row]
  return child(child(at, 'w:trPr'), 'w:trHeight')?.attributes['w:hRule'] === 'exact'
}
function inRows(doc: DocReader, placed: readonly PlacedStrip[]): readonly Found[] {
  return placed.flatMap(({ strip }) => {
    if (strip.kind === 'text') return []
    const { block: table } = strip.table,
      exact = table !== undefined && isExact(doc, table, strip.index)
    return strip.cells.flatMap((c): readonly Found[] => {
      const down = c.inside.reduce((most, p) => Math.max(most, p.y + p.strip.height), 0)
      return [
        ...(exact && c.block !== undefined && !c.joined && down > strip.height + little
          ? [{ at: c.block, block: c.block, error: tooMuchText }]
          : []),
        ...inRows(doc, c.inside),
      ]
    })
  })
}
function tooBigOn(doc: DocReader, pages: DocumentPages): readonly Found[] {
  return Array.from({ length: pages.count }, (_, i) => i).flatMap((i) => {
    const size = pages.sizeOf(i),
      parts = pages.parts(i)
    if (size === undefined || parts === undefined) return []
    const tables = pages
      .cellsOn(i)
      .filter(({ frame }) => frame.x + frame.width > size.width + little)
      .map(({ table }): Found => ({ at: table, block: table, error: wider }))
    const drawings = pages
      .drawingsOn(i)
      .filter(
        ({ frame: f }) =>
          f.x < -little ||
          f.y < -little ||
          f.x + f.width > size.width + little ||
          f.y + f.height > size.height + little,
      )
      .map(({ address, block }): Found => ({ at: address, block, error: cutOff }))
    return [...tables, ...drawings, ...inRows(doc, [...parts.body, ...parts.header, ...parts.footer, ...parts.notes])]
  })
}
const stepsIn = ({ edits }: Recorded): readonly Step[] =>
  edits.flatMap((e) => {
    const read = readAs(Steps, e.recorded)
    return Result.isSuccess(read) ? read.success.steps : []
  })
function concerned(doc: DocReader, recorded: Recorded): 'all' | ReadonlySet<BlockId> {
  const steps = stepsIn(recorded),
    out = new Set<BlockId>(),
    home = (id: BlockId): void => {
      const top = doc
        .storyOf(id)
        ?.pathTo(id)
        .map((e) => readBlockId(e.attributes['k']))
        .find((x) => x !== undefined)
      if (top !== undefined) out.add(top)
    }
  for (const s of steps) {
    if (s.kind === 'slot' || s.kind === 'part') return 'all'
    const made = s.kind === 'instead' ? [doc.treeOf(s)] : s.kind === 'put' ? elementsOf(doc.treeOf(s)) : []
    if (made.some((e) => e.name === 'w:sectPr' || child(child(e, 'w:pPr'), 'w:sectPr') !== undefined)) return 'all'
    for (const id of [
      ...made.flatMap((e) => readBlockId(e.attributes['k']) ?? []),
      ...(s.kind === 'instead' ? [s.of] : s.kind === 'move' ? s.ids : []),
    ])
      home(id)
  }
  return out
}
export function fitsNoMore(
  doc: DocReader,
  recorded: Recorded,
  fonts: FontBook,
  pagesNow: () => DocumentPages,
): readonly TooBig[] {
  const blocks = concerned(doc, recorded),
    isConcerned = (id: BlockId): boolean =>
      blocks === 'all' ||
      (doc.storyOf(id)?.pathTo(id) ?? []).some((e) => {
        const own = readBlockId(e.attributes['k'])
        return own !== undefined && blocks.has(own)
      })
  if (
    ![...doc.blocks.filter((b) => b.kind === 'table').map((b) => b.id), ...picturesOf(doc).map((p) => p.block)].some(
      isConcerned,
    )
  )
    return []
  const pages = pagesNow(),
    found = [
      ...new Map(
        tooBigOn(doc, pages)
          .filter((f) => isConcerned(f.block))
          .map((f) => [`${f.at} ${f.error}`, f]),
      ).values(),
    ]
  if (found.length === 0) return []
  const before = beforeIt(doc, recorded)
  if (before === undefined) return []
  const had = new Set(tooBigOn(before, documentPages(before, fonts, pages)).map((f) => `${f.at} ${f.error}`))
  return found
    .filter((f) => !had.has(`${f.at} ${f.error}`))
    .flatMap((f) => {
      const anchor = doc.anchorFor(f.at),
        place = anchor === undefined ? undefined : doc.addressOf(anchor)
      return place === undefined ? [] : [{ place, error: f.error }]
    })
}
