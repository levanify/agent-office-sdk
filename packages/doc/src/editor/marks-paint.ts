import type { Frame } from '@office/draw'
import { surfaceOf } from '@office/draw/editor'
import { readSpot } from '../model/address.ts'
import { child } from '@office/ooxml'
import { readBlockId, type BlockId } from '../model/ids.ts'
import { blockIn } from '../read/places.ts'
import { placeFrom } from '@office/core'
import { deskColours as colours, authorColours } from './desk-colours.data.ts'
import { frameOnDesk, pagesSeen, type Desk } from './desk.ts'
import type { DocView } from './doc-view.ts'
import { gripsOf } from './grips.ts'
import type { LaidPages } from './page-source.ts'
import { picturesOnPage } from './pictures-on-page.ts'
import { cellsIn, cellsOnPage } from './table-places.ts'
import { textIn } from './stretch-edits.ts'

type Put = (page: number, frame: Frame, how: (context: CanvasRenderingContext2D, at: Frame) => void) => void
interface Sheet { readonly view: DocView; readonly desk: Desk; readonly laid: LaidPages; readonly from: number; readonly to: number; readonly put: Put }
const filled = (colour: string) => (context: CanvasRenderingContext2D, { x, y, width, height }: Frame): void => { context.fillStyle = colour; context.fillRect(x, y, width, height) }
const under = (colour: string, dash: readonly number[], thick = 1.5) => (context: CanvasRenderingContext2D, { x, y, width, height }: Frame): void => { context.strokeStyle = colour; context.lineWidth = thick; context.setLineDash(dash); context.beginPath(); context.moveTo(x, y + height - thick / 2); context.lineTo(x + width, y + height - thick / 2); context.stroke(); context.setLineDash([]) }
export const authorColour = (name: string): string => authorColours[Array.from(name).reduce((sum, c) => (sum * 31 + (c.codePointAt(0) ?? 0)) % 9973, 7) % authorColours.length] ?? colours.change

export class MarksPaint {
  readonly draw = (view: DocView, canvas: HTMLCanvasElement, desk: Desk, laid: LaidPages): void => {
    const surface = surfaceOf(canvas), seen = pagesSeen(desk), from = seen[0]?.index ?? 0, to = seen.at(-1)?.index ?? -1
    if (surface === undefined) return
    const { context, width, height } = surface
    context.globalAlpha = 1
    context.clearRect(0, 0, width, height)
    const put: Put = (page, frame, how) => { const at = frameOnDesk(desk, page, frame); if (at !== undefined) how(context, { ...at, x: at.x - desk.x, y: at.y - desk.y }) }, sheet: Sheet = { view, desk, laid, from, to, put }
    edges(sheet, context)
    changes(sheet)
    margin(sheet)
    found(sheet)
    holds(sheet)
    chosen(sheet)
    composing(sheet)
    picture(sheet)
    column(sheet, context)
  }
}
const stretch = ({ laid, from, to, put }: Sheet, block: string, first: number, last: number, how: Parameters<Put>[2]): void => { const id = readBlockId(block); if (id !== undefined && last > first) for (const { page, frame } of laid.framesOf({ block: id, offset: first }, { block: id, offset: last }, { from, to })) put(page, frame, how) }
function shownBlocks({ laid, from, to }: Sheet): ReadonlySet<BlockId> { const all = new Set<BlockId>(); for (let page = from; page <= to; page++) for (const line of laid.linesOn(page)) all.add(line.block); return all }
function edges({ view, desk, laid, from, to }: Sheet, context: CanvasRenderingContext2D): void {
  if (view.writing.flow?.where !== 'edge') return
  for (let page = from; page <= to; page++) {
    const place = desk.pages[page], lines = laid.linesOn(page), head = lines.filter((l) => l.part === 'header'), foot = lines.filter((l) => l.part === 'footer'), body = lines.filter((l) => l.part === 'body')
    if (place === undefined) continue
    const x = place.left - desk.x, y = place.top - desk.y, below = head.length === 0 ? 0 : Math.max(...head.map((l) => l.top + l.height)) + 6, above = foot.length === 0 ? place.height / desk.scale : Math.min(...foot.map((l) => l.top)) - 6
    context.fillStyle = colours.dim
    if (body.length > 0) context.fillRect(x, y + below * desk.scale, place.width, (above - below) * desk.scale)
    context.font = '11px ui-sans-serif, system-ui, sans-serif'
    for (const [at, says] of [[below, 'Header'], [above, 'Footer']] as const) {
      if (says === 'Header' ? head.length === 0 : foot.length === 0) continue
      context.strokeStyle = colours.edgeLine
      context.lineWidth = 1
      context.setLineDash([4, 3])
      context.beginPath(); context.moveTo(x, y + at * desk.scale); context.lineTo(x + place.width, y + at * desk.scale); context.stroke()
      context.setLineDash([])
      context.fillStyle = colours.edgeWords
      context.fillText(says, x + 10, y + at * desk.scale + (says === 'Header' ? 14 : -6))
    }
  }
}
function changes(sheet: Sheet): void {
  const { view: { doc }, laid, from, to, put } = sheet
  if (!doc.paths.includes(doc.main)) return
  for (const block of shownBlocks(sheet)) {
    const p = doc.find(block)
    if (p === undefined) continue
    let any: string | undefined
    for (const piece of doc.inline(p).pieces) {
      const change = piece.inserted ?? piece.deleted
      if (change === undefined) continue
      const colour = authorColour(change.attributes['w:author'] ?? '')
      any = colour
      if (piece.deleted === undefined) { stretch(sheet, block, piece.from, piece.to, under(colour, [])); continue }
      const caret = laid.caretAt({ block, offset: piece.from })
      if (caret !== undefined && caret.page >= from && caret.page <= to) put(caret.page, { x: caret.x, y: caret.top, width: 0, height: caret.height }, (context, at) => { context.fillStyle = colour; context.fillRect(at.x - 0.75, at.y + 2, 1.5, at.height - 2); context.beginPath(); context.moveTo(at.x - 4, at.y); context.lineTo(at.x + 4, at.y); context.lineTo(at.x, at.y + 5); context.fill() })
    }
    const mark = child(child(p, 'w:pPr'), 'w:rPr'), own = child(mark, 'w:ins') ?? child(mark, 'w:del') ?? child(child(p, 'w:pPr'), 'w:pPrChange')
    if (any === undefined && own === undefined) continue
    const lines: Frame[] = [], colour = any ?? authorColour(own?.attributes['w:author'] ?? '')
    for (let page = from; page <= to; page++) for (const l of laid.linesOn(page)) if (l.block === block) { lines.push({ x: l.x, y: l.top, width: 0, height: l.height }); put(page, { x: 26, y: l.top - 1, width: 1.5, height: l.height + 2 }, filled(colour)) }
  }
}
function margin(sheet: Sheet): void {
  const { view: { doc }, put, laid, from, to } = sheet, { comments } = doc.margin
  for (const c of comments) {
    const spot = c.open ? readSpot(c.at) : undefined
    if (spot?.words !== undefined) stretch(sheet, spot.block, spot.words.from, spot.words.to, (context, at) => { filled(colours.comment)(context, at); under(colours.commentLine, [], 1)(context, at) })
    else if (spot !== undefined && c.id === sheet.view.commentShown) stretch(sheet, spot.block, 0, textIn(doc, spot.block).length, filled(colours.comment))
  }
  for (const l of sheet.view.links.all) {
    const home = blockIn(doc, placeFrom(l.id)), piece = home?.element.name !== 'w:p' ? [] : doc.inline(home.element).pieces.filter((x) => x.control !== undefined && child(child(x.control, 'w:sdtPr'), 'w:tag')?.attributes['w:val'] === `office:${l.id}`), [first] = piece, last = piece.at(-1)
    if (home === undefined || first === undefined || last === undefined) continue
    for (const { page, frame } of laid.framesOf({ block: home.id, offset: first.from }, { block: home.id, offset: last.to }, { from, to })) put(page, { ...frame, height: frame.height + 1 }, under(l.state === 'current' ? colours.link : l.state === 'changed' || l.state === 'gone' ? colours.old : colours.break, l.state === 'current' ? [1.5, 2] : [4, 2], 1.5))
  }
}
function found(sheet: Sheet): void {
  const { view } = sheet
  if (view.found.length === 0) return
  const shown = shownBlocks(sheet)
  view.found.forEach((f, i) => { if (i === view.foundNow || shown.has(readBlockId(f.block) ?? view.doc.body.id)) stretch(sheet, f.block, f.from, f.to, filled(i === view.foundNow ? colours.foundNow : colours.found)) })
}
function holds({ view, laid, from, to, put }: Sheet): void {
  const { held, me } = view.host.view()
  for (const [place, person] of held) {
    if (person.connection === me?.connection) continue
    const block = readBlockId(blockIn(view.doc, placeFrom(place))?.id)
    if (block === undefined) continue
    for (let page = from; page <= to; page++) { const lines = laid.linesOn(page).filter((l) => l.block === block), [top] = lines, last = lines.at(-1); if (top !== undefined && last !== undefined) put(page, { x: Math.min(...lines.map((l) => l.x)) - 9, y: top.top, width: 2, height: last.top + last.height - top.top }, filled(person.colour)) }
  }
}
function chosen({ view, laid, from, to, put }: Sheet): void {
  const { writer, flow } = view.writing, { table } = view.look, { over } = writer, colour = writer.focused ? colours.chosen : colours.chosenAway
  if (writer.nothingChosen || flow === undefined) return
  if (table?.many === true) {
    const cells = cellsIn(view.doc, table)
    for (let page = from; page <= to; page++) for (const c of cellsOnPage(laid, page)) if (cells.has(c.cell)) put(page, c.frame, filled(colour))
    return
  }
  const first = readBlockId(over.from.block), last = readBlockId(over.to.block)
  if (first === undefined || last === undefined) return
  for (const { page, frame } of laid.framesOf({ block: first, offset: over.from.at }, { block: last, offset: over.to.at }, { from, to })) put(page, frame, filled(colour))
  const start = flow.at.get(first) ?? 0, end = flow.at.get(last) ?? 0
  for (let page = from; page <= to; page++) {
    const lines = laid.linesOn(page)
    lines.forEach((line, i) => { const at = flow.at.get(line.block), ends = lines[i + 1]?.block !== line.block; if (at !== undefined && at >= start && at < end && ends) put(page, { x: line.x + line.width, y: line.top, width: 4, height: line.height }, filled(colour)) })
  }
}
function composing(sheet: Sheet): void {
  const { draft } = sheet.view.writing.writer
  if (draft?.composing !== undefined) stretch(sheet, draft.block, draft.composing.from, draft.composing.to, under(colours.composing, []))
}
function picture({ view, laid, from, to, put }: Sheet): void {
  const { picture: address, drag } = view.state
  if (address === undefined) return
  for (let page = from; page <= to; page++) {
    const here = picturesOnPage(laid, page).find((p) => p.address === address)
    if (here === undefined) continue
    put(page, drag?.kind === 'size' || drag?.kind === 'move' ? drag.now : here.frame, (context, at) => {
      context.strokeStyle = colours.accent
      context.lineWidth = 1.5
      context.strokeRect(at.x, at.y, at.width, at.height)
      if (!view.canEdit || here.chart) return
      for (const { x, y } of gripsOf(at)) { context.fillStyle = colours.paper; context.fillRect(x - 4, y - 4, 8, 8); context.strokeRect(x - 3.5, y - 3.5, 7, 7) }
    })
  }
}
function column({ view, desk }: Sheet, context: CanvasRenderingContext2D): void {
  const { drag } = view.state, page = drag?.kind === 'column' ? desk.pages[drag.page] : undefined
  if (drag?.kind !== 'column' || page === undefined) return
  const x = page.left - desk.x + (drag.from + drag.by) * desk.scale
  context.strokeStyle = colours.accent
  context.lineWidth = 1
  context.beginPath(); context.moveTo(x, Math.max(0, page.top - desk.y)); context.lineTo(x, page.top - desk.y + page.height); context.stroke()
}
