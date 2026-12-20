import { frozen, isRefusal, record, refuse, type Refusal } from '@office/core'
import { drawText, fromBase64, layoutText, plainParagraph, shapePath, turned, type FontBook, type Instruction, type Media, type PageDrawing, type Pages } from '@office/draw'
import { z } from 'zod'
import { Board, scene, type BoardReader, type FrameId } from '../model/frame.ts'
import { segments } from './media.ts'
import { routes } from './routes.ts'

export const crop = record({ x: z.number(), y: z.number(), width: z.number().positive(), height: z.number().positive() }).refine(box =>
  Number.isFinite(box.x + box.width) && Number.isFinite(box.y + box.height) && box.x + box.width > box.x && box.y + box.height > box.y)
export const plain = Object.freeze({ preset: 'rect', fill: '#ffffff', colour: '#192738', bold: false, italic: false, size: 14 })
type Box = z.output<typeof crop>
interface Page { readonly bounds: Box; readonly title: string; readonly scale: number; readonly root?: FrameId }
type Placed = ReturnType<typeof scene>[number]

export function visibleBoard(state: BoardReader, root?: FrameId) {
  const selected = new Set<FrameId>()
  const members = []
  for (const frame of scene(state)) {
    if (frame.hidden || (frame.parent === null ? root !== undefined && root !== frame.id : !selected.has(frame.parent))) continue
    const local = state.frames.get(frame.id)
    if (local === undefined) continue
    selected.add(frame.id)
    members.push(local)
  }
  const board = new Board(state.title, members)
  for (const edge of state.edges.values()) if (selected.has(edge.from.id) && selected.has(edge.to.id)) board.connect(edge)
  return board
}

function rectangle(x: number, y: number, width: number, height: number) {
  return 'M' + x + ' ' + y + 'L' + (x + width) + ' ' + y + 'L' + (x + width) + ' ' + (y + height) + 'L' + x + ' ' + (y + height) + 'Z'
}
function offset(x: number, y: number, inside: readonly Instruction[]): Instruction {
  return { kind: 'group', matrix: [1, 0, 0, 1, x, y], inside }
}
export function labelLayout(text: string, font: { readonly family: string; readonly bold: boolean; readonly italic: boolean },
  colour: string, size: number, frame: Box, fonts: FontBook) {
  const paragraphs = text.split(/\r\n?|\n/).map(line => plainParagraph([{ font, colour, size, text: line }], { align: 'center' }))
  return layoutText(paragraphs, { frame, wrap: true, anchor: 'middle' }, fonts)
}

type AddMedia = (name: string, picture: Media) => void
function face(item: Placed, addMedia: AddMedia, warn: (note: string) => void, fonts: FontBook): readonly Instruction[] | Refusal {
  const { artwork, width, height } = item
  if (artwork?.kind === 'ink') return segments(artwork.samples, artwork.width, artwork.colour)
  if (artwork?.kind === 'picture') {
    addMedia(item.id, { bytes: fromBase64(artwork.data), type: artwork.type })
    return [{ kind: 'picture', media: item.id, frame: { x: 0, y: 0, width, height } }]
  }
  if (item.binding !== undefined || item.sheet !== undefined || item.matrix !== undefined || item.branches !== undefined || item.calendar !== undefined) {
    warn('Only the frame label is included for embedded content')
  }
  const { preset, fill, colour, bold, italic, size } = item.style ?? plain
  const shape = shapePath(preset === 'diamond' ? 'diamond' : 'rect', width, height)
  if (shape === undefined) return refuse('unsupported', 'Choose an exportable shape')
  const label = labelLayout(item.label, { family: 'Arial', bold, italic }, colour, size, shape.textFrame, fonts)
  for (const message of label.notExact) warn(message)
  const instructions: Instruction[] = []
  for (const outline of shape.paths) instructions.push({ kind: 'path', path: outline.path, fill: { kind: 'solid', colour: fill }, stroke: { colour: '#44566c', width: 1 } })
  return [...instructions, ...drawText(label)]
}

function draw(state: BoardReader, page: Page, addMedia: AddMedia, fonts: FontBook): PageDrawing | Refusal {
  const board = visibleBoard(state, page.root), inside: Instruction[] = [], notes = new Set<string>()
  const { title, bounds: { x, y, width, height }, scale } = page
  for (const item of scene(board)) {
    const area = item.paint
    if (area === null || area.right <= x || area.left >= x + width || area.bottom <= y || area.top >= y + height) continue
    const content = face(item, addMedia, note => notes.add(note), fonts)
    if (isRefusal(content)) return content
    const angle = item.style?.degrees ?? 0
    const clip = rectangle(area.left - item.x, area.top - item.y, area.right - area.left, area.bottom - area.top)
    inside.push(offset(item.x - x, item.y - y, [{ kind: 'clip', path: clip, inside: angle === 0 ? content : [
      { kind: 'group', matrix: turned(angle, item.width / 2, item.height / 2), inside: content },
    ] }]))
  }
  const edges = routes(board)
  if (isRefusal(edges)) return edges
  for (const edge of edges) {
    if (edge.points.every(p => p.x < x) || edge.points.every(p => p.x > x + width) || edge.points.every(p => p.y < y) || edge.points.every(p => p.y > y + height)) continue
    const colour = '#192738'
    const line: Instruction[] = [{ kind: 'path', path: edge.arrow.path, stroke: { width: 2, colour } }]
    for (const head of edge.arrow.heads) line.push({ kind: 'path', path: head.path, fill: { kind: 'solid', colour } })
    if (edge.label.text !== '') {
      const box = { x: edge.label.x - edge.origin.x - 100, y: edge.label.y - edge.origin.y - 24, width: 200, height: 20 }
      const label = labelLayout(edge.label.text, { family: 'Arial', bold: false, italic: false }, colour, 12, box, fonts)
      line.push(...drawText(label))
      for (const message of label.notExact) notes.add(message)
    }
    inside.push(offset(edge.origin.x - x, edge.origin.y - y, line))
  }
  const scaled: Instruction = { kind: 'group', matrix: [scale, 0, 0, scale, 0, 0], inside: [{ kind: 'clip', path: rectangle(0, 0, width, height), inside }] }
  return { width: width * scale, height: height * scale, title, instructions: [scaled], notExact: Array.from(notes) }
}

export function pages(state: BoardReader, plan: readonly Page[], fonts: FontBook): Pages | Refusal {
  const media = new Map<string, Media>(), drawings: PageDrawing[] = []
  for (const item of plan) {
    const drawing = draw(state, item, (key, value) => media.set(key, value), fonts)
    if (isRefusal(drawing)) return drawing
    drawings.push(frozen(item.root === undefined ? { ...drawing, width: Math.ceil(drawing.width), height: Math.ceil(drawing.height) } : drawing))
  }
  return {
    count: drawings.length, page: index => drawings[index],
    media: path => {
      const picture = media.get(path)
      return picture === undefined ? undefined : { type: picture.type, bytes: picture.bytes.slice() }
    },
  }
}
