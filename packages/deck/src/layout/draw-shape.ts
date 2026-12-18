import { dashLengths, shadowBehind, shadowNote, turned, withHeads, type Frame, type Instruction, type Matrix, type Stroke } from '@office/draw'
import { child, numberAt, type Element } from '@office/ooxml'
import { mixed } from '../model/colour.ts'
import { chainOf, lookOf, type Chain } from '../model/inherit.ts'
import { onSlide, positionIn, type ShapePosition } from '../model/position.ts'
import { toPoints } from '../model/ids.ts'
import { fillIn, readFill, type Fill } from '../model/read-fill.ts'
import { effectsOf, fillOf, lineOf, type Line, type OuterShadow } from '../model/read-look.ts'
import { geometryOf } from './geometry.ts'
import { filled, owned, picture } from './paint-fill.ts'
import { paintingFor, textAroundFor, type PageWork } from './page-work.ts'
import { drawnText, grownHeight, hasWords, layReady, readyText, type LaidText, type ReadyText } from './shape-text.ts'

export interface DrawnShape { readonly position: ShapePosition; readonly instructions: readonly Instruction[]; readonly text?: LaidText | undefined }

export function matrixOf({ x, y, width, height, rotation, flipH, flipV }: ShapePosition): Matrix {
  const [c, s, , , e, f] = turned(rotation, x + width / 2, y + height / 2), across = flipH ? -1 : 1, down = flipV ? -1 : 1, left = x + (flipH ? width : 0), top = y + (flipV ? height : 0)
  return [c * across, s * across, -s * down, c * down, c * left - s * top + e, s * left + c * top + f]
}
export function strokeOf({ ink, width, dash, ownDash, cap, join }: Line): Stroke {
  const thick = Math.max(width, 0.25), dashes = ownDash === undefined ? dashLengths(dash, thick) : ownDash.length === 0 ? undefined : ownDash.map((n) => n * thick)
  return { colour: ink.colour, width: thick, cap, join, ...(dashes === undefined ? {} : { dash: dashes }), ...(ink.opacity === 1 ? {} : { opacity: ink.opacity }) }
}
interface Outline { readonly path: string; readonly filled: boolean; readonly line: number }
function shadowOf(shadow: OuterShadow, outlines: readonly Outline[], position: ShapePosition): readonly Instruction[] {
  const { ink, blur, distance, angle, turns } = shadow, matrix = matrixOf(position), still = !turns
  const inside: readonly Instruction[] = [{ kind: 'group', matrix, inside: shadowBehind(outlines, { blur, distance: still ? 0 : distance, angle, colour: ink.colour, opacity: ink.opacity }) }], [a, b] = turned(angle, 0, 0)
  return still ? [{ kind: 'group', matrix: [1, 0, 0, 1, distance * a, distance * b], inside }] : inside
}
const shades: ReadonlyMap<string, readonly [string, number]> = new Map<string, readonly [string, number]>([['lighten', ['#FFFFFF', 0.4]], ['lightenLess', ['#FFFFFF', 0.2]], ['darken', ['#000000', 0.4]], ['darkenLess', ['#000000', 0.2]]])
function shaded(fill: Fill, shade: string): Fill {
  const change = shades.get(shade), mix = (colour: string): string => (change === undefined ? colour : mixed(change[0], colour, change[1]))
  return change === undefined ? fill : fill.kind === 'solid' ? { ...fill, ink: { ...fill.ink, colour: mix(fill.ink.colour) } } : fill.kind === 'gradient' ? { ...fill, stops: fill.stops.map((s) => ({ ...s, colour: mix(s.colour) })) } : fill
}
export function groupFill(groups: readonly Element[], { palette }: PageWork): Fill | undefined {
  for (const group of [...groups].reverse()) { const e = fillIn(child(group, 'p:grpSpPr')); if (e !== undefined && e.name !== 'a:grpFill') return readFill(e, palette) }
  return undefined
}

export function placeText(frame: Frame, { flipH, flipV, x, y, width, height, rotation }: ShapePosition, turn: number): { readonly frame: Frame; readonly matrix: Matrix } {
  const mirrored = flipH !== flipV, placed = { ...frame, x: mirrored ? width - frame.x - frame.width : frame.x }
  return { frame: placed, matrix: matrixOf({ x, y, width, height, rotation: rotation + turn + (flipV ? 180 : 0), flipH: false, flipV: false }) }
}
function ownTextFrame(shape: Element, position: ShapePosition): Frame | undefined {
  const own = child(shape, 'p:txXfrm'), from = child(own, 'a:off'), size = child(own, 'a:ext'), at = child(child(lookOf(shape), 'a:xfrm'), 'a:off')
  if (own === undefined || position.rotation !== 0) return undefined
  const points = (e: Element | undefined, name: string): number => toPoints(numberAt(e, name) ?? 0)
  return { x: points(from, 'x') - points(at, 'x'), y: points(from, 'y') - points(at, 'y'), width: points(size, 'cx'), height: points(size, 'cy') }
}
export function grown(position: ShapePosition, ready: ReadyText | undefined, frameWidth: number, lost: number, work: PageWork): ShapePosition {
  if (ready === undefined || ready.settings.fit !== 'grow' || !ready.settings.changed || !ready.settings.wrap) return position
  const height = grownHeight(ready, frameWidth, work.cache) + lost, { anchor } = ready.settings, up = anchor === 'top' ? 0 : anchor === 'middle' ? (height - position.height) / 2 : height - position.height
  return { ...position, height, y: position.y - up }
}

function seesThrough(photo: Fill | undefined, fill: Fill, { deck }: PageWork): boolean {
  const media = photo?.kind !== 'picture' || fill.kind !== 'none' || photo.media === undefined ? undefined : deck.media(photo.media)
  return media !== undefined && (media.type === 'image/svg+xml' || media.type === 'image/gif' || media.type === 'image/png' && media.bytes[25] !== 2 && media.bytes[25] !== 0)
}

export interface ShapeAsk { readonly shape: Element; readonly groups: readonly Element[]; readonly of: string; readonly prompts?: boolean }
export function drawShape({ shape, groups, of }: ShapeAsk, work: PageWork): DrawnShape | undefined {
  const chain: Chain = chainOf(work.around, shape), found = positionIn(chain), painting = paintingFor(work, of), text = textAroundFor(work, of)
  if (found === undefined) return undefined
  const ready = readyText({ chain, shape, around: work.around, text, cache: work.cache }), placed = onSlide(found, groups), usual = shape.name === 'p:cxnSp' ? 'line' : 'rect'
  const before = geometryOf(chain, usual, placed.width, placed.height).geometry, position = grown(placed, ready, before.textFrame.width, placed.height - before.textFrame.height, work), { width, height, rotation } = position
  const { geometry, preset, known } = geometryOf(chain, usual, width, height), frame: Frame = { x: 0, y: 0, width, height }
  if (!known) work.note(`A shape of the kind "${preset ?? ''}" is drawn as a rectangle`)
  const fill: Fill = shape.name === 'p:pic' ? fillOf(chain, work.around, work.palette, undefined) : shape.name === 'p:cxnSp' ? { kind: 'none' } : fillOf(chain, work.around, work.palette, groupFill(groups, work))
  const line = lineOf(chain, work.around, work.palette), effects = effectsOf(chain, work.around, work.palette), inside: Instruction[] = [], outlines: Outline[] = []
  effects.notes.forEach(work.note)
  line?.notes.forEach(work.note)
  const own = shape.name === 'p:pic' ? child(shape, 'p:blipFill') : undefined, photo = own === undefined ? undefined : readFill(own, work.palette)
  for (const part of geometry.paths) {
    if (part.path === '') continue
    const closed = part.fill !== 'none', stroke = line === undefined || !part.stroke ? undefined : strokeOf(line), headed = stroke === undefined ? undefined : withHeads(part.path, stroke.width, line?.start, line?.end)
    if (closed) inside.push(...filled(part.path, frame, shaded(fill, part.fill), rotation, painting))
    if (closed && photo?.kind === 'picture') inside.push(...picture(photo, preset === 'rect' ? undefined : part.path, frame, painting))
    if (stroke !== undefined && headed !== undefined) {
      inside.push({ kind: 'path', path: headed.path, stroke, ...owned(of) })
      for (const head of headed.heads) inside.push({ kind: 'path', path: head.path, ...(head.filled ? { fill: { kind: 'solid', colour: stroke.colour, ...(stroke.opacity === undefined ? {} : { opacity: stroke.opacity }) } } : { stroke: { ...stroke, dash: [] } }), ...owned(of) })
    }
    if ((closed && (fill.kind !== 'none' || photo !== undefined)) || stroke !== undefined) outlines.push({ path: part.path, filled: closed && (fill.kind !== 'none' || photo !== undefined), line: stroke?.width ?? 0 })
  }
  const out: Instruction[] = []
  if (effects.shadow !== undefined && seesThrough(photo, fill, work)) work.note('The shadow of a picture that is partly clear is not drawn')
  else if (effects.shadow !== undefined && outlines.length > 0) { work.note(shadowNote); out.push(...shadowOf(effects.shadow, outlines, position)) }
  if (inside.length > 0) out.push({ kind: 'group', matrix: matrixOf(position), inside, ...owned(of) })
  const laid = ready === undefined || !hasWords(ready.paragraphs) && of === '' ? undefined : layText(ready, ownTextFrame(shape, position) ?? geometry.textFrame, position, work, of)
  if (laid !== undefined && hasWords(laid.paragraphs)) out.push({ kind: 'group', matrix: laid.matrix, inside: drawnText(laid), ...owned(of) })
  return { position, instructions: out, text: laid }
}
function layText(ready: ReadyText, textFrame: Frame, position: ShapePosition, work: PageWork, of: string): LaidText {
  const { frame, matrix } = placeText(textFrame, position, ready.settings.rotation)
  return layReady(ready, frame, matrix, { cache: work.cache, text: textAroundFor(work, of) })
}
