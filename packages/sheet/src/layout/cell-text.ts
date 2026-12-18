import { largest, smallest } from '../model/extremes.ts'
import { drawText, layoutText, rectangle, turned, type Frame, type Instruction, type Paragraph, type TextLayout } from '@office/draw'
import type { Cell } from '../model/cell.ts'
import { contentOfCell, onScreen, type CellContent, type ContentView } from './cell-content.ts'
import type { CellLook, CellLooks } from './cell-looks.ts'
import { paragraphsOf } from './cell-paragraphs.ts'
import { stateMark } from './state-marks.ts'

export interface CellPicture { readonly instructions: readonly Instruction[]; readonly left: number; readonly right: number; readonly reaches: boolean; readonly notExact: readonly string[] }
export interface TextPlace {
  readonly frame: Frame
  readonly roomLeft: (need: number) => number
  readonly roomRight: (need: number) => number
  readonly of: string
  readonly colour: string | undefined
  readonly inset: number
  readonly hidden: boolean
}
export const leftGap = 1.5, rightGap = 2.25, bottomGap = 0.75
type Across = 'left' | 'center' | 'right' | 'justify' | 'distributed'

export function drawCell(cell: Cell, looks: CellLooks, look: CellLook, place: TextPlace, view: ContentView): CellPicture {
  const { frame } = place, { alignment } = look.style, room = frame.width - leftGap - rightGap, wide = alignment.turn === 0 ? Math.floor(room / 0.75 / look.digit + 0.01) : undefined
  const content = contentOfCell(cell, looks, look, wide, view), mark = stateMark(cell, frame, place.of), bare = { instructions: mark, left: frame.x, right: frame.x + frame.width, reaches: false, notExact: [] }
  if (content.kind === 'empty' || place.hidden || frame.height < 1) return bare
  const picture = write(cell, content, looks, look, place)
  return mark.length === 0 ? picture : { ...picture, instructions: [...picture.instructions, ...mark] }
}
const rightward = /^[^\p{L}]*[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/u
const acrossOf = (look: CellLook, { kind, shown }: CellContent): Across => {
  const { across } = look.style.alignment
  return across === 'general' ? (kind === 'number' ? 'right' : kind !== 'text' ? 'center' : rightward.test(shown.text) ? 'right' : 'left') : across === 'fill' ? 'left' : across === 'centerContinuous' ? 'center' : across
}
function write(cell: Cell, content: CellContent, looks: CellLooks, look: CellLook, place: TextPlace): CellPicture {
  const { frame, of } = place, { alignment } = look.style, across = acrossOf(look, content), { shown } = content, stacked = alignment.turn === 255
  const indent = (across === 'left' || across === 'right' || across === 'distributed' ? alignment.indent : 0) * 3 * looks.step
  const left = frame.x + leftGap + (across === 'right' ? 0 : indent) + place.inset, room = Math.max(0, frame.x + frame.width - rightGap - (across === 'left' ? 0 : indent) - left), colour = place.colour ?? shown.colour
  const flat = alignment.turn === 0, wrap = content.kind === 'text' && (alignment.wrap || alignment.across === 'justify' || alignment.across === 'distributed' || alignment.down === 'justify' || alignment.down === 'distributed')
  if (flat && content.kind !== 'text' && (shown.impossible || (!alignment.shrink && onScreen(shown.text, looks, look) > room + 0.8))) {
    return finish(hashes(cell, content, looks, look, place, room, left, colour), place, false)
  }
  if (flat && shown.fill !== undefined && !wrap) return filled(cell, content, looks, look, place, left, room, colour)
  if (stacked) return finish(layoutText(paragraphsOf(cell, { ...content, shown: { ...shown, skips: [], text: Array.from(shown.text).join('\n') } }, looks, look, { wrap: true, align: 'center', scale: 1, colour, of }), boxed(frame, left, room, false, alignment.down, look), looks.fonts), place, false)
  if (!flat) return turnedText(paragraphsOf(cell, content, looks, look, { wrap, align: 'left', scale: 1, colour, of }), looks, look, place, alignment.across === 'general' ? (alignment.turn === 90 ? 'right' : 'left') : across, wrap)
  if (alignment.across === 'fill' && content.kind === 'text') return repeated(cell, content, looks, look, place, left, room, colour)
  let scale = 1, paragraphs = paragraphsOf(cell, content, looks, look, { wrap, align: across, scale, colour, of }), laid = layoutText(paragraphs, boxed(frame, left, room, wrap, alignment.down, look), looks.fonts)
  if (!wrap && laid.width > room && (alignment.shrink || content.kind !== 'text')) {
    scale = Math.max(0.1, room / laid.width)
    if (!alignment.shrink && scale > 0.85) paragraphs = squeezed(paragraphs, laid.width - room)
    else paragraphs = paragraphsOf(cell, content, looks, look, { wrap, align: across, scale, colour, of })
    laid = layoutText(paragraphs, boxed(frame, left, room, wrap, alignment.down, look), looks.fonts)
  }
  return finish(laid, place, !wrap && content.kind === 'text' && !alignment.shrink)
}
const boxed = (frame: Frame, left: number, width: number, wrap: boolean, down: CellLook['style']['alignment']['down'], look: CellLook): Parameters<typeof layoutText>[1] => {
  const extra = down === 'top' || down === 'justify' || down === 'distributed' ? Math.max(0, look.line - look.size * 1.2) / 2 : 0
  return { frame: { x: left, y: frame.y - extra, width, height: Math.max(0, frame.height - bottomGap) }, wrap, anchor: down === 'center' ? 'middle' : down === 'bottom' ? 'bottom' : 'top' }
}
function squeezed(paragraphs: readonly Paragraph[], by: number): readonly Paragraph[] {
  const letters = paragraphs.reduce((n, p) => n + p.runs.reduce((m, r) => m + r.text.length, 0), 0), less = by / Math.max(1, letters)
  return paragraphs.map((p) => ({ ...p, runs: p.runs.map((r) => ({ ...r, spacing: (r.spacing ?? 0) - less })) }))
}
function hashes(cell: Cell, content: CellContent, looks: CellLooks, look: CellLook, { frame, of }: TextPlace, room: number, left: number, colour: string | undefined): TextLayout {
  const one = onScreen('#', looks, look), text = '#'.repeat(Math.max(1, Math.floor((room + 0.8) / one)))
  const paragraphs = paragraphsOf(cell, { kind: 'number', shown: { ...content.shown, text, skips: [], fill: undefined } }, looks, look, { wrap: false, align: 'left', scale: 1, colour, of }), box = boxed(frame, left, room, false, look.style.alignment.down, look)
  const laid = layoutText(paragraphs, box, looks.fonts)
  return laid.width > room && text.length > 1 ? layoutText(squeezed(paragraphs, laid.width - room), box, looks.fonts) : laid
}
function repeated(cell: Cell, content: CellContent, looks: CellLooks, look: CellLook, place: TextPlace, left: number, room: number, colour: string | undefined): CellPicture {
  const width = looks.fonts.width(content.shown.text, look.font) * look.size, times = width <= 0 ? 1 : Math.max(1, Math.min(1000, Math.floor(room / width)))
  const shown = { ...content.shown, skips: [], text: content.shown.text.repeat(times) }
  return finish(layoutText(paragraphsOf({ ...cell, rich: undefined }, { ...content, shown }, looks, look, { wrap: false, align: 'left', scale: 1, colour, of: place.of }), boxed(place.frame, left, room, false, look.style.alignment.down, look), looks.fonts), place, false)
}
function filled(cell: Cell, content: CellContent, looks: CellLooks, look: CellLook, place: TextPlace, left: number, room: number, colour: string | undefined): CellPicture {
  const { shown } = content, { at = 0, character = ' ' } = shown.fill ?? {}, how = { wrap: false, scale: 1, colour, of: place.of }, plain = { ...cell, rich: undefined }, box = boxed(place.frame, left, room, false, look.style.alignment.down, look)
  const part = (text: string, skips: CellContent['shown']['skips'], align: 'left' | 'right'): TextLayout => layoutText(paragraphsOf(plain, { ...content, shown: { ...shown, text, skips } }, looks, look, { ...how, align }), box, looks.fonts)
  const before = part(shown.text.slice(0, at), shown.skips.filter((s) => s.at < at), 'left'), after = part(shown.text.slice(at), shown.skips.filter((s) => s.at >= at).map((s) => ({ ...s, at: s.at - at })), 'right')
  const each = looks.fonts.width(character, look.font) * look.size, gap = room - before.width - after.width, times = character === ' ' || each <= 0 ? 0 : Math.max(0, Math.floor(gap / each))
  const middle = times === 0 ? undefined : layoutText(paragraphsOf(plain, { ...content, shown: { ...shown, text: character.repeat(times), skips: [] } }, looks, look, { ...how, align: 'left' }), { ...box, frame: { ...box.frame, x: left + before.width } }, looks.fonts)
  if (gap < -1) return finish(layoutText(paragraphsOf(plain, content, looks, look, { ...how, align: 'right' }), box, looks.fonts), place, content.kind === 'text')
  const all = [before, after, ...(middle === undefined ? [] : [middle])]
  return { instructions: all.flatMap(drawText), left: place.frame.x, right: place.frame.x + place.frame.width, reaches: false, notExact: before.notExact }
}
function turnedText(paragraphs: readonly Paragraph[], looks: CellLooks, look: CellLook, place: TextPlace, across: Across, wrap: boolean): CellPicture {
  const { frame } = place, { turn, down } = look.style.alignment, inside = { x: frame.x + leftGap, y: frame.y + 0.75, width: Math.max(0, frame.width - leftGap - rightGap), height: Math.max(0, frame.height - 2.25) }
  const degrees = turn > 90 ? turn - 90 : 0 - turn
  if (turn === 90 || turn === 180) {
    const up = turn === 90, align = down === 'center' ? 'center' as const : (down === 'bottom') === up ? 'left' as const : 'right' as const
    const anchor = across === 'center' ? 'middle' as const : (across === 'right') === up ? 'bottom' as const : 'top' as const
    return finish(layoutText(paragraphs.map((p) => ({ ...p, align })), { frame: inside, wrap, anchor, turn: up ? 270 : 90 }, looks.fonts), place, false)
  }
  const laid = layoutText(paragraphs, { frame: { x: 0, y: 0, width: 0, height: 0 }, wrap: false, anchor: 'top' }, looks.fonts), [a, b, c, d] = turned(degrees, 0, 0)
  const xs = [0, a * laid.width, c * laid.height, a * laid.width + c * laid.height], ys = [0, b * laid.width, d * laid.height, b * laid.width + d * laid.height]
  const width = largest(xs, -Infinity) - smallest(xs, Infinity), height = largest(ys, -Infinity) - smallest(ys, Infinity)
  const x = inside.x - smallest(xs, Infinity) + (inside.width - width) * (across === 'right' ? 1 : across === 'center' ? 0.5 : 0), y = inside.y - smallest(ys, Infinity) + (inside.height - height) * (down === 'bottom' ? 1 : down === 'center' ? 0.5 : 0)
  const drawn: readonly Instruction[] = [{ kind: 'group', matrix: [a, b, c, d, x, y], inside: drawText(laid) }], tall = height > inside.height + 1
  return { instructions: tall ? [{ kind: 'clip', path: rectangle(frame.x - 1000, frame.y, frame.width + 2000, frame.height), inside: drawn }] : drawn, left: x + smallest(xs, Infinity), right: x + largest(xs, -Infinity), reaches: false, notExact: laid.notExact }
}
function finish(laid: TextLayout, place: TextPlace, spills: boolean): CellPicture {
  const { frame } = place, drawn = drawText(laid), end = frame.x + frame.width
  if (laid.matrix !== undefined) return { instructions: laid.overflow > 0 || laid.width > frame.height ? [{ kind: 'clip', path: rectangle(frame.x, frame.y, frame.width, frame.height), inside: drawn }] : drawn, left: frame.x, right: end, reaches: false, notExact: laid.notExact }
  let from = Infinity, to = -Infinity
  for (const { line, left } of laid.lines) { from = Math.min(from, left + line.x); to = Math.max(to, left + line.x + line.width) }
  const least = spills && from < frame.x ? frame.x - place.roomLeft(frame.x - from) : frame.x, most = spills && to > end ? end + place.roomRight(to - end) : end
  const over = from < least - 0.05 || to > most + 0.05, high = laid.height > frame.height + 2
  return {
    instructions: over || high ? [{ kind: 'clip', path: rectangle(least, frame.y, most - least, frame.height), inside: drawn }] : drawn,
    left: Math.max(least, Math.min(frame.x, from)), right: Math.min(most, Math.max(end, to)), reaches: spills && (from < frame.x || to > end), notExact: laid.notExact,
  }
}
