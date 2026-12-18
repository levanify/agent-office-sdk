import { child, type Element } from '@office/ooxml'
import type { Section } from '../model/flow.ts'
import { pageShape, type PageShape } from '../model/measures.ts'
import { numberText } from '../model/number-text.ts'
import { valueOf, wholeOf } from '../model/tree.ts'
import type { DocReader } from '../model/doc.ts'
import { fillColumn, isEmpty, type Filled, type NoteRoom, type Queue } from './fill-column.ts'
import type { PlacedStrip, Stack } from './strips.ts'

export interface Region { readonly columns: readonly { readonly x: number; readonly width: number; readonly filled: Filled }[]; readonly top: number; readonly height: number; readonly line: boolean }
export interface LaidPage { readonly section: Section; readonly shape: PageShape; readonly top: number; readonly bottom: number; readonly regions: readonly Region[]; readonly number: number; readonly label: string; readonly first: boolean; readonly empty: boolean; readonly limits: readonly string[] }
export interface EdgeRoom { readonly top: number; readonly bottom: number }
export interface Plan {
  readonly doc: DocReader
  readonly stackFor: (section: Section, width: number) => Stack
  readonly edges: (section: Section, shape: PageShape, first: boolean, number: number) => EdgeRoom
  readonly notes: (width: number) => NoteRoom
}
interface Open { readonly section: Section; readonly shape: PageShape; readonly room: EdgeRoom; readonly regions: readonly Region[]; readonly y: number; readonly used: number; readonly number: number; readonly first: boolean }

const startOf = (properties: Element): string => valueOf(properties, 'w:type') ?? 'nextPage'
const numbersOf = (properties: Element): { readonly start: number | undefined; readonly look: string } => { const e = child(properties, 'w:pgNumType'); return { start: wholeOf(e?.attributes['w:start']), look: e?.attributes['w:fmt'] ?? 'decimal' } }
function shownShape(properties: Element): PageShape {
  const shape = pageShape(properties), { columns } = shape, count = columns.length, gaps = columns.slice(0, -1).reduce((sum, c) => sum + c.after, 0), width = (shape.width - shape.left - shape.right - gaps) / count
  return unequal(shape) && width > 12 ? { ...shape, columns: columns.map((c, i) => ({ width, after: i === count - 1 ? 0 : c.after })) } : shape
}
const unequal = ({ columns }: PageShape): boolean => columns.some((c) => Math.abs(c.width - (columns[0]?.width ?? 0)) > 1)
function limitsOf(properties: Element): readonly string[] {
  const restarts = valueOf(child(properties, 'w:footnotePr'), 'w:numRestart') ?? 'continuous', turned = valueOf(properties, 'w:textDirection') ?? 'lrTb'
  return [
    ...(unequal(pageShape(properties)) ? ['Columns of different widths are drawn with the same width'] : []), ...(restarts === 'continuous' ? [] : ['Footnotes that start again at 1 on a page or in a section are numbered through the whole document']),
    ...(turned === 'lrTb' ? [] : ['Text that runs from top to bottom is drawn from left to right']), ...(child(properties, 'w:lnNumType') === undefined ? [] : ['Line numbers are not drawn']),
  ]
}
const placedIn = (region: Region): readonly PlacedStrip[] => region.columns.flatMap((c) => c.filled.placed)

export function paginate({ doc, stackFor, edges, notes }: Plan): readonly LaidPage[] {
  const pages: LaidPage[] = []
  let open: Open | undefined
  const close = (): void => {
    if (open === undefined) return
    const { section, shape, room, regions, number, first } = open
    pages.push({ section, shape, top: room.top, bottom: room.bottom, regions, number, label: numberText(number, numbersOf(section.properties).look), first, empty: regions.every((r) => placedIn(r).length === 0), limits: limitsOf(section.properties) })
    open = undefined
  }
  const begin = (section: Section, number: number, first: boolean): Open => {
    const shape = shownShape(section.properties), room = edges(section, shape, first, number)
    return open = { section, shape, room, regions: [], y: room.top, used: 0, number, first }
  }
  const nextNumber = (): number => (open?.number ?? pages.at(-1)?.number ?? 0) + 1
  const { sections } = doc
  for (const [i, section] of sections.entries()) {
    const shape = shownShape(section.properties), width = shape.columns[0]?.width ?? 400, kind = i === 0 ? 'nextPage' : startOf(section.properties), { start } = numbersOf(section.properties)
    const joins = open !== undefined && (kind === 'continuous' || kind === 'nextColumn') && open.shape.width === shape.width && open.shape.height === shape.height
    let queue: Queue = { strips: stackFor(section, width).strips, at: 0, rest: undefined }, page: Open, begun = !joins
    if (joins && open !== undefined) page = open
    else {
      const wanted = start ?? nextNumber()
      close()
      const odd = kind === 'oddPage' || kind === 'evenPage', right = !odd || (wanted % 2 === 1) === (kind === 'oddPage')
      if (!right && pages.length > 0) { begin(section, wanted, false); close() }
      page = begin(section, right ? wanted : wanted + 1, true)
    }
    const after = sections[i + 1], balanced = shape.columns.length > 1 && after !== undefined && startOf(after.properties) === 'continuous'
    const noteRoom = notes(width)
    let column = 0, natural = false
    for (;;) {
      const top = page.y, room = page.room.bottom - page.used - top, filled: Filled[] = [], fresh = page.regions.length === 0
      const fill = (limit: number): { readonly columns: readonly Filled[]; readonly queue: Queue; readonly ended: Filled['ended'] } => {
        const columns: Filled[] = []
        let left = queue, ended: Filled['ended']
        for (column = 0; column < shape.columns.length && !isEmpty(left); column++) {
          const one = fillColumn(left, limit, noteRoom, { fresh: fresh || column > 0 || !joins, gap: begun || !natural })
          columns.push(one)
          left = one.queue
          if (one.ended === 'page') { ended = 'page'; break }
        }
        return { columns, queue: left, ended }
      }
      let done = fill(room)
      if (balanced && isEmpty(done.queue) && done.ended === undefined && done.columns.length > 0) {
        let low = 0, high = room
        for (let n = 0; n < 14; n++) { const middle = (low + high) / 2, tried = fill(middle); if (isEmpty(tried.queue) && tried.columns.every((c) => c.height <= middle + 0.1)) { high = middle; done = tried } else low = middle }
      }
      filled.push(...done.columns)
      const { left } = shape, progress = done.queue.at > queue.at || done.queue.rest !== queue.rest
      let x = left
      const columns = filled.map((f, n) => { const at = x, own = shape.columns[n]; x += (own?.width ?? width) + (own?.after ?? 0); return { x: at, width: own?.width ?? width, filled: f } })
      const height = filled.reduce((most, f) => Math.max(most, f.height), 0)
      page = open = { ...page, regions: [...page.regions, { columns, top, height, line: shape.line }], y: top + height, used: page.used + filled.reduce((most, f) => Math.max(most, noteRoom.heightOf(f.notes)), 0) }
      queue = done.queue
      if (isEmpty(queue)) { if (done.ended === 'page' && after !== undefined) close(); break }
      natural = done.ended !== 'page'
      begun = !natural
      if (!progress && fresh) { queue = { ...queue, at: queue.at + 1, rest: undefined }; if (isEmpty(queue)) break }
      const number = nextNumber()
      close()
      page = begin(section, number, false)
    }
  }
  close()
  return pages.length === 0 ? [] : pages
}
