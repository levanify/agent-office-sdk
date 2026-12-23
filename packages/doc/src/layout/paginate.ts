import { child, type Element } from '@office/ooxml'
import type { Section } from '../model/flow.ts'
import { mirroredMargins, pageShape, type PageShape } from '../model/measures.ts'
import { numberText } from '../model/number-text.ts'
import { evenPages } from '../model/section-changes.ts'
import { valueOf, wholeOf } from '../model/tree.ts'
import type { DocReader } from '../model/doc.ts'
import { fillColumn, hasText, isEmpty, type Column, type Filled, type Queue } from './fill-column.ts'
import { BodyLines } from './line-numbers.ts'
import { keptFill } from './kept-fills.ts'
import type { FilledPage, LayoutMemory } from './layout-work.ts'
import { sameFeet, type Foot, type NoteArea } from './note-area.ts'
import type { StripSource } from './strip-source.ts'

export interface Region {
  readonly columns: readonly { readonly x: number; readonly width: number; readonly filled: Filled }[]
  readonly top: number
  readonly height: number
  readonly line: boolean
}
export interface LaidPage {
  readonly continuous?: true
  readonly section: Section
  readonly shape: PageShape
  readonly top: number
  readonly bottom: number
  readonly regions: readonly Region[]
  readonly number: number
  readonly label: string
  readonly first: boolean
  readonly empty: boolean
  readonly limits: readonly string[]
}
export interface EdgeRoom {
  readonly top: number
  readonly bottom: number
}
export interface Plan {
  readonly doc: DocReader
  readonly memory: LayoutMemory
  readonly stripsFor: (section: Section, width: number, varying: boolean) => StripSource
  readonly edges: (section: Section, shape: PageShape, first: boolean, number: number) => EdgeRoom
  readonly notes: (width: number) => NoteArea
}
interface Open {
  readonly section: Section
  readonly shape: PageShape
  readonly room: EdgeRoom
  readonly regions: readonly Region[]
  readonly y: number
  readonly used: number
  readonly number: number
  readonly first: boolean
  readonly limits: readonly string[]
}

const startOf = (properties: Element): string => valueOf(properties, 'w:type') ?? 'nextPage'
const numbersOf = (properties: Element): { readonly start: number | undefined; readonly look: string } => {
  const e = child(properties, 'w:pgNumType')
  return { start: wholeOf(e?.attributes['w:start']), look: e?.attributes['w:fmt'] ?? 'decimal' }
}
const unequal = ({ columns }: PageShape): boolean => columns.some((c) => c.width !== columns[0]?.width)
function limitsOf(properties: Element): readonly string[] {
  const restarts = valueOf(child(properties, 'w:footnotePr'), 'w:numRestart') ?? 'continuous',
    turned = valueOf(properties, 'w:textDirection') ?? 'lrTb'
  return [
    ...(unequal(pageShape(properties))
      ? ['Paragraphs and tables that span unequal columns keep their initial width']
      : []),
    ...(restarts === 'continuous' || restarts === 'eachSect'
      ? []
      : ['A page-specific footnote restart is shown with continuous numbering']),
    ...(turned === 'lrTb' ? [] : ['Text that runs from top to bottom is drawn from left to right']),
  ]
}
const isBlank = ({ columns }: Region): boolean =>
  columns.every(({ filled }) => filled.placed.length === 0 && filled.feet === undefined)
const closed = ({ section, shape, room, regions, number, first, limits }: Open): LaidPage => ({
  section,
  shape,
  top: room.top,
  bottom: room.bottom,
  regions,
  number,
  label: numberText(number, numbersOf(section.properties).look),
  first,
  empty: regions.every(isBlank),
  limits,
})

interface Page {
  readonly shape: PageShape
  readonly room: number
  readonly fresh: boolean
  readonly gap: boolean
  readonly later: boolean
  readonly balanced: boolean
}
function fillPage(queue: Queue, { shape, room, fresh, gap, later, balanced }: Page, notes: NoteArea): FilledPage {
  let looked = queue.at + 1
  const fill = (limit: number): Omit<FilledPage, 'looked'> => {
    const columns: Filled[] = []
    let left = queue,
      ended: FilledPage['ended']
    for (let column = 0; column < shape.columns.length && !isEmpty(left); column++) {
      const width = shape.columns[column]?.width
      if (width !== undefined) left = { ...left, strips: left.strips.atWidth(width, left.at, left.rest !== undefined) }
      const one: Column = fillColumn(left, limit, notes, { fresh: fresh || column > 0 || later, gap })
      columns.push(one)
      looked = Math.max(looked, one.looked)
      left = one.queue
      if (one.ended === 'page') {
        ended = 'page'
        break
      }
    }
    return { columns, queue: left, ended }
  }
  let done = fill(room)
  if (balanced && isEmpty(done.queue) && done.ended === undefined && done.columns.length > 0) {
    let low = 0,
      high = room
    for (let n = 0; n < 14; n++) {
      const middle = (low + high) / 2,
        tried = fill(middle)
      if (isEmpty(tried.queue) && tried.columns.every((c) => c.height <= middle + 0.1)) {
        high = middle
        done = tried
      } else low = middle
    }
  }
  return { ...done, looked }
}

export function* paginate({ doc, memory, stripsFor, edges, notes }: Plan): Generator<LaidPage, undefined> {
  const lines = new BodyLines(doc, memory.cache)
  const { sections } = doc,
    mirror = mirroredMargins(doc),
    inPairs = mirror || evenPages(doc)
  let open: Open | undefined,
    last = 0,
    physical = 0,
    carried: readonly Foot[] = []
  const facing = (paper: PageShape): PageShape =>
    mirror && physical % 2 === 0 ? { ...paper, left: paper.right, right: paper.left } : paper
  const begin = (
    section: Section,
    paper: PageShape,
    limits: readonly string[],
    number: number,
    first: boolean,
  ): Open => {
    physical++
    const shape = facing(paper)
    const room = edges(section, shape, first, number)
    last = number
    return { section, shape, room, regions: [], y: room.top, used: 0, number, first, limits }
  }
  for (const [i, section] of sections.entries()) {
    const shape = pageShape(section.properties),
      varying = unequal(shape),
      limits = limitsOf(section.properties),
      width = shape.columns[0]?.width ?? 400,
      kind = i === 0 ? 'nextPage' : startOf(section.properties),
      { start } = numbersOf(section.properties)
    const joins =
      open !== undefined &&
      (kind === 'continuous' || kind === 'nextColumn') &&
      open.shape.width === shape.width &&
      open.shape.height === shape.height
    let queue: Queue = { strips: stripsFor(section, width, varying), at: 0, rest: undefined, feet: carried },
      page: Open,
      begun = !joins
    if (joins && open !== undefined) page = open
    else {
      const wanted = start ?? last + 1,
        sided = kind === 'oddPage' || kind === 'evenPage',
        number = sided && (wanted % 2 === 1) !== (kind === 'oddPage') ? wanted + 1 : wanted,
        passes = inPairs ? number % 2 === last % 2 : start === undefined && number !== wanted
      if (open !== undefined) yield closed(open)
      if (passes && i > 0) yield closed(begin(section, shape, limits, last + 1, false))
      page = begin(section, shape, limits, number, true)
    }
    const after = sections[i + 1],
      balanced = shape.columns.length > 1 && after !== undefined && startOf(after.properties) === 'continuous',
      area = notes(width),
      goesOnAfter =
        after !== undefined && Math.abs((pageShape(after.properties).columns[0]?.width ?? 400) - width) < 0.05
    let natural = false
    open = page
    for (;;) {
      const top: number = page.y,
        fresh: boolean = page.regions.length === 0,
        how: Page = {
          shape,
          room: page.room.bottom - page.used - top,
          fresh,
          gap: begun || !natural,
          later: !joins,
          balanced,
        }
      const key = `${how.room}/${area.separator(false)}/${area.separator(true)}/${shape.columns.length}/${how.fresh ? 1 : 0}${how.gap ? 1 : 0}${how.later ? 1 : 0}${balanced ? 1 : 0}`,
        done = varying
          ? fillPage(queue, how, area)
          : keptFill(memory, queue, key, area, () => fillPage(queue, how, area)),
        filled = done.columns
      const progress =
        done.queue.at > queue.at || done.queue.rest !== queue.rest || !sameFeet(done.queue.feet, queue.feet)
      let x = (page.section === section ? page.shape : facing(shape)).left
      const columns = filled.map((f, n) => {
        const at = x,
          own = shape.columns[n]
        const size = own?.width ?? width
        const gap = shape.columns[n - 1]?.after ?? 0
        const left = n === 0 ? at : (shape.line ? gap / 2 : gap) - 1
        const right = n === shape.columns.length - 1 ? shape.width - at - size : 0
        x += size + (own?.after ?? 0)
        return { x: at, width: size, filled: lines.column(f, section, physical, { left, width: size, right }) }
      })
      const height = filled.reduce((most, f) => Math.max(most, f.height), 0)
      open = page = {
        ...page,
        regions: [...page.regions, { columns, top, height, line: shape.line }],
        y: top + height,
        used: page.used + filled.reduce((most, f) => Math.max(most, f.feet?.height ?? 0), 0),
      }
      ;({ queue } = done)
      if (isEmpty(queue) || (!hasText(queue) && goesOnAfter)) {
        carried = queue.feet
        if ((done.ended === 'page' || carried.length > 0) && after !== undefined) {
          yield closed(page)
          open = undefined
        }
        break
      }
      natural = done.ended !== 'page'
      begun = !natural
      if (!progress && fresh) {
        queue = { ...queue, at: queue.at + 1, rest: undefined }
        if (isEmpty(queue)) break
      }
      yield closed(page)
      open = page = begin(section, shape, limits, last + 1, false)
    }
  }
  if (open !== undefined) yield closed(open)
  return undefined
}
