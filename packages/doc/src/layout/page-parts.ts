import { rectangle, type Instruction } from '@office/draw'
import { child } from '@office/ooxml'
import { readBorders } from '../model/lines.ts'
import { drawStrips, textsIn } from './draw-strips.ts'
import { seatAlong, type FloatRoom } from './float-place.ts'
import { ruled } from './ink.ts'
import type { PageParts } from './layout-work.ts'
import type { LaidPage } from './paginate.ts'
import type { PlacedStrip, Strip } from './strips.ts'
import type { DocReader } from '../model/doc.ts'

const samePlaced = (a: readonly PlacedStrip[], b: readonly PlacedStrip[]): boolean => a.length === b.length && a.every((p, i) => { const q = b[i]; return q !== undefined && p.x === q.x && p.y === q.y && sameStrip(p.strip, q.strip) })
function sameStrip(a: Strip, b: Strip): boolean {
  if (a === b) return true
  if (a.kind === 'text') return b.kind === 'text' && a.text === b.text && a.laid === b.laid && a.line === b.line && a.left === b.left && a.lead === b.lead && a.height === b.height && a.opens === b.opens && a.closes === b.closes && a.dress?.to === b.dress?.to
  return b.kind === 'row' && a.height === b.height && a.cells.length === b.cells.length && a.cells.every((c, i) => { const d = b.cells[i]; return d !== undefined && c.x === d.x && c.width === d.width && c.fill === d.fill && JSON.stringify(c.lines) === JSON.stringify(d.lines) && samePlaced(c.inside, d.inside) })
}
export const sameParts = (a: PageParts, b: PageParts): boolean => samePlaced(a.body, b.body) && samePlaced(a.notes, b.notes) && samePlaced(a.edges, b.edges) && a.rules.length === b.rules.length

function floatsOn({ shape }: LaidPage, placed: readonly PlacedStrip[], behind: boolean): readonly Instruction[] {
  const out: Instruction[] = [], across = { page: [0, shape.width], margin: [shape.left, shape.width - shape.right] } as const, down = { page: [0, shape.height], margin: [Math.abs(shape.top), shape.height - Math.abs(shape.bottom)] } as const
  for (const { strip, x, y, cell } of textsIn(placed)) for (const f of strip.floats) {
    if (f.behind !== behind) continue
    const column = cell !== undefined ? [cell.x, cell.x + cell.width] as const : shape.columns.length > 1 ? [x, x + (shape.columns[0]?.width ?? 0)] as const : across.margin, rowsRoom: FloatRoom = { ...down, own: [y, y + strip.height] }
    out.push(...f.draw(seatAlong(child(f.anchor, 'wp:positionH'), f.width, { ...across, own: column }), seatAlong(child(f.anchor, 'wp:positionV'), f.height, rowsRoom)))
  }
  return out
}
function frameAround(doc: DocReader, { section, shape }: LaidPage): readonly Instruction[] {
  const e = child(section.properties, 'w:pgBorders')
  if (e === undefined) return []
  const b = readBorders(doc.formatting.sheet.theme, e), page = e.attributes['w:offsetFrom'] === 'page', gap = (line: { readonly space: number } | undefined): number => line?.space ?? 0
  const left = page ? gap(b.left) : shape.left - gap(b.left), right = page ? shape.width - gap(b.right) : shape.width - shape.right + gap(b.right), top = page ? gap(b.top) : Math.abs(shape.top) - gap(b.top), bottom = page ? shape.height - gap(b.bottom) : shape.height - Math.abs(shape.bottom) + gap(b.bottom)
  return [...ruled(b.top, `M${left} ${top}H${right}`, [0, 1]), ...ruled(b.bottom, `M${left} ${bottom}H${right}`, [0, 1]), ...ruled(b.left, `M${left} ${top}V${bottom}`, [1, 0]), ...ruled(b.right, `M${right} ${top}V${bottom}`, [1, 0])]
}
export function drawParts(doc: DocReader, page: LaidPage, { body, notes, edges, rules }: PageParts): readonly Instruction[] {
  const all = [...edges, ...body], between = page.regions.flatMap((r) => (r.line ? r.columns.slice(1).map((c, i): Instruction => { const left = r.columns[i], x = ((left?.x ?? 0) + (left?.width ?? 0) + c.x) / 2; return { kind: 'path', path: `M${x} ${r.top}V${r.top + r.height}`, stroke: { colour: '#000000', width: 0.5 } } }) : []))
  return [...floatsOn(page, all, true), ...drawStrips(edges, 0, 0), ...drawStrips(body, 0, 0), ...between, ...rules.map(({ x, y }): Instruction => ({ kind: 'path', path: rectangle(x, y, 144, 0.5), fill: { kind: 'solid', colour: '#000000' } })), ...drawStrips(notes, 0, 0), ...frameAround(doc, page), ...floatsOn(page, all, false)]
}
function addNotes(placed: readonly PlacedStrip[], add: (why: string) => void): void {
  for (const { strip } of placed) {
    if (strip.kind === 'text') { strip.text.notExact.forEach(add); strip.laid.shaped.notExact.forEach(add); continue }
    strip.table.notExact.forEach(add)
    for (const c of strip.cells) addNotes(c.inside, add)
  }
}
export function notExactIn({ body, notes, edges }: PageParts): readonly string[] { const out = new Set<string>(); for (const placed of [edges, body, notes]) addNotes(placed, (why) => { out.add(why) }); return [...out] }
