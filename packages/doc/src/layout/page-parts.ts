import { rectangle, type Instruction } from '@office/draw'
import { child, type Element } from '@office/ooxml'
import { readBorders } from '../model/lines.ts'
import { drawStrips, textsIn } from './draw-strips.ts'
import { ruled } from './ink.ts'
import type { PageParts } from './layout-work.ts'
import type { LaidPage } from './paginate.ts'
import type { PlacedStrip, Strip } from './strips.ts'
import { frameOfFloat } from './things-on-page.ts'
import type { DocReader } from '../model/doc.ts'

const samePlaced = (a: readonly PlacedStrip[], b: readonly PlacedStrip[]): boolean =>
  a.length === b.length &&
  a.every((p, i) => {
    const q = b[i]
    return q !== undefined && p.x === q.x && p.y === q.y && p.brokeKeep === q.brokeKeep && sameStrip(p.strip, q.strip)
  })
function sameStrip(a: Strip, b: Strip): boolean {
  if (a === b) return true
  if (a.kind === 'text')
    return (
      b.kind === 'text' &&
      a.counter?.value === b.counter?.value &&
      a.counter?.distance === b.counter?.distance &&
      a.counter?.room.left === b.counter?.room.left &&
      a.counter?.room.width === b.counter?.room.width &&
      a.counter?.room.right === b.counter?.room.right &&
      a.text === b.text &&
      a.laid === b.laid &&
      a.line === b.line &&
      a.left === b.left &&
      a.lead === b.lead &&
      a.height === b.height &&
      a.opens === b.opens &&
      a.closes === b.closes &&
      a.dress?.to === b.dress?.to
    )
  return (
    b.kind === 'row' &&
    a.height === b.height &&
    a.cells.length === b.cells.length &&
    a.cells.every((c, i) => {
      const d = b.cells[i]
      return (
        d !== undefined &&
        c.x === d.x &&
        c.width === d.width &&
        c.fill === d.fill &&
        JSON.stringify(c.lines) === JSON.stringify(d.lines) &&
        samePlaced(c.inside, d.inside)
      )
    })
  )
}
export const sameParts = (a: PageParts, b: PageParts): boolean =>
  samePlaced(a.body, b.body) &&
  samePlaced(a.notes, b.notes) &&
  samePlaced(a.header, b.header) &&
  samePlaced(a.footer, b.footer) &&
  a.rules.length === b.rules.length &&
  a.rules.every((r, i) => r.x === b.rules[i]?.x && r.y === b.rules[i].y && r.width === b.rules[i].width)

function floatsOn(page: LaidPage, placed: readonly PlacedStrip[], behind: boolean): readonly Instruction[] {
  return [...textsIn(placed)].flatMap((seated) =>
    seated.strip.floats.flatMap((f) => {
      if (f.behind !== behind) return []
      const { x, y } = frameOfFloat(page, seated, f)
      return f.draw(x, y)
    }),
  )
}
function frameAround(doc: DocReader, { shape }: LaidPage, e: Element): readonly Instruction[] {
  const b = readBorders(doc.formatting.sheet.theme, e),
    page = e.attributes['w:offsetFrom'] === 'page',
    gap = (line: { readonly space: number } | undefined): number => line?.space ?? 0
  const left = page ? gap(b.left) : shape.left - gap(b.left),
    right = page ? shape.width - gap(b.right) : shape.width - shape.right + gap(b.right),
    top = page ? gap(b.top) : Math.abs(shape.top) - gap(b.top),
    bottom = page ? shape.height - gap(b.bottom) : shape.height - Math.abs(shape.bottom) + gap(b.bottom)
  return [
    ...ruled(b.top, `M${left} ${top}H${right}`, [0, 1]),
    ...ruled(b.bottom, `M${left} ${bottom}H${right}`, [0, 1]),
    ...ruled(b.left, `M${left} ${top}V${bottom}`, [1, 0]),
    ...ruled(b.right, `M${right} ${top}V${bottom}`, [1, 0]),
  ]
}
export function paintedBorder(doc: DocReader, page: LaidPage) {
  const frame = child(page.section.properties, 'w:pgBorders')
  if (frame === undefined || page.continuous === true || page.regions.length === 0) return undefined
  const display = frame.attributes['w:display']
  if (page.first ? display === 'notFirstPage' : display === 'firstPage') return undefined
  return { behind: frame.attributes['w:zOrder'] === 'back', strokes: frameAround(doc, page, frame) }
}
export function drawParts(
  border: ReturnType<typeof paintedBorder>,
  page: LaidPage,
  { body, notes, header, footer, rules }: PageParts,
): readonly Instruction[] {
  const edges = [...header, ...footer],
    all = [...edges, ...body],
    between = page.regions.flatMap((r) =>
      r.line
        ? r.columns.slice(1).map((c, i): Instruction => {
            const left = r.columns[i],
              x = ((left?.x ?? 0) + (left?.width ?? 0) + c.x) / 2
            return {
              kind: 'path',
              path: `M${x} ${r.top}V${r.top + r.height}`,
              stroke: { colour: '#000000', width: 0.5 },
            }
          })
        : [],
    )
  return [
    ...floatsOn(page, all, true),
    ...(border?.behind === true ? border.strokes : []),
    ...drawStrips(edges, 0, 0),
    ...drawStrips(body, 0, 0),
    ...between,
    ...rules.map(({ x, y, width }): Instruction => ({
      kind: 'path',
      path: rectangle(x, y, width, 0.5),
      fill: { kind: 'solid', colour: '#000000' },
    })),
    ...drawStrips(notes, 0, 0),
    ...(border?.behind === false ? border.strokes : []),
    ...floatsOn(page, all, false),
  ]
}
function addNotes(placed: readonly PlacedStrip[], add: (why: string) => void): void {
  for (const { strip, brokeKeep } of placed) {
    if (brokeKeep === true) add('A group of lines or rows was too tall to keep together in one column')
    if (strip.kind === 'text') {
      const note = strip.counter?.note
      if (note !== undefined) add(note)
      strip.text.notExact.forEach(add)
      strip.laid.shaped.notExact.forEach(add)
      continue
    }
    strip.table.notExact.forEach(add)
    for (const c of strip.cells) addNotes(c.inside, add)
  }
}
export function notExactIn({ body, notes, header, footer }: PageParts): readonly string[] {
  const out = new Set<string>()
  for (const placed of [header, footer, body, notes])
    addNotes(placed, (why) => {
      out.add(why)
    })
  return [...out]
}
