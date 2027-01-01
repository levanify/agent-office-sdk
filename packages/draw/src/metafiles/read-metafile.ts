import { attempt } from '@office/ooxml'
import { Result } from 'effect'
import type { FontBook } from '../fonts/font-book.ts'
import type { Instruction, Matrix } from '../model/drawing.ts'
import { Bytes } from '../pictures/bytes.ts'
import { frameOf, tidy } from './affine.ts'
import { Collected } from './collected.ts'
import { Gdi } from './gdi.ts'
import { PlusPlayer, type NestedDrawing } from './plus-player.ts'
import { playEmf, plusSign } from './read-emf.ts'
import { isWmf, playWmf, wmfHead } from './read-wmf.ts'
import { Words, type Decode } from './words.ts'

export interface MetafileTools {
  readonly fonts: FontBook
  readonly decode: Decode
}
export interface MetafileDrawing extends NestedDrawing {
  readonly families: readonly string[]
}
interface Frame {
  readonly width: number
  readonly height: number
  readonly toPage: Matrix
  readonly perMillimetre: readonly [number, number]
}
const perPoint = 72 / 25.4,
  deepest = 3,
  emfSign = 0x464d4520,
  perDot = 0.75
const damaged = 'A metafile is damaged and is not drawn'

function emfFrame(bytes: Uint8Array): Frame | undefined {
  const r = new Bytes(bytes).to(8),
    bounds = [r.signed32(), r.signed32(), r.signed32(), r.signed32()] as const,
    frame = [r.signed32(), r.signed32(), r.signed32(), r.signed32()] as const,
    across = r.to(72).signed32(),
    down = r.signed32(),
    wide = r.signed32(),
    high = r.signed32()
  const perMillimetre = [
      across > 0 && wide > 0 ? across / wide : 96 / 25.4,
      down > 0 && high > 0 ? down / high : 96 / 25.4,
    ] as const,
    usable = frame[2] > frame[0] && frame[3] > frame[1]
  const [left, top, right, bottom] = usable
      ? [
          (frame[0] / 100) * perMillimetre[0],
          (frame[1] / 100) * perMillimetre[1],
          (frame[2] / 100) * perMillimetre[0],
          (frame[3] / 100) * perMillimetre[1],
        ]
      : [bounds[0], bounds[1], bounds[2] + 1, bounds[3] + 1],
    x = perPoint / perMillimetre[0],
    y = perPoint / perMillimetre[1]
  return right <= left || bottom <= top
    ? undefined
    : {
        width: (right - left) * x,
        height: (bottom - top) * y,
        toPage: [x, 0, 0, y, -left * x, -top * y],
        perMillimetre,
      }
}
function plusKind(bytes: Uint8Array): 'none' | 'alone' | 'both' {
  for (let at = 0; at + 24 <= bytes.length;) {
    const r = new Bytes(bytes).to(at),
      type = r.whole32(),
      size = r.whole32()
    if (size < 8) return 'none'
    if (type === 70 && r.to(at + 12).whole32() === plusSign)
      return r.whole16() === 0x4001 && (r.whole16() & 1) === 1 ? 'both' : 'alone'
    at += size
  }
  return 'none'
}
export function readMetafile(bytes: Uint8Array, tools: MetafileTools, depth = 0): MetafileDrawing | undefined {
  const drawn = attempt((): MetafileDrawing | undefined => {
    if (new Bytes(bytes).to(40).whole32() !== emfSign) return readWmf(bytes, tools, depth)
    const kind = plusKind(bytes),
      first = readEmf(bytes, tools, depth, kind !== 'none')
    if (kind !== 'both' || first === undefined || first.notes.length === 0) return first
    const plain = readEmf(bytes, tools, depth, false)
    return plain !== undefined && plain.marks.length > 0 && plain.notes.length < first.notes.length ? plain : first
  }, RangeError)
  return Result.getOrElse(drawn, () => ({
    width: 72,
    height: 72,
    marks: [],
    inside: new Map(),
    families: [],
    notes: [damaged],
  }))
}
function drawnBy(out: Collected, words: Words, { width, height }: Pick<Frame, 'width' | 'height'>): MetafileDrawing {
  return {
    width,
    height,
    marks: out.finished(),
    inside: out.inside,
    families: words.families,
    notes: [...out.notes, ...words.notes()],
  }
}
function readEmf(
  bytes: Uint8Array,
  { fonts, decode }: MetafileTools,
  depth: number,
  usesPlus: boolean,
): MetafileDrawing | undefined {
  const frame = emfFrame(bytes)
  if (frame === undefined) return undefined
  const out = new Collected(),
    words = new Words(fonts, decode, out),
    gdi = new Gdi(out, words, frame.toPage, frame.perMillimetre),
    paper = `M0 0H${tidy(frame.width)}V${tidy(frame.height)}H0Z`
  const nested = (inner: Uint8Array): NestedDrawing | undefined =>
    depth >= deepest ? undefined : readMetafile(inner, { fonts, decode }, depth + 1)
  playEmf(gdi, bytes, usesPlus ? new PlusPlayer(gdi, paper, nested) : undefined)
  gdi.rasters.settle()
  return drawnBy(out, words, frame)
}
function readWmf(bytes: Uint8Array, tools: MetafileTools, depth: number): MetafileDrawing | undefined {
  if (!isWmf(bytes)) return undefined
  const head = wmfHead(bytes),
    inner = head.inner === undefined || depth >= deepest ? undefined : readMetafile(head.inner, tools, depth + 1)
  if (inner !== undefined && inner.marks.length > 0) return inner
  const play = (left: number, top: number, wide: number, high: number): MetafileDrawing => {
    const out = new Collected(),
      words = new Words(tools.fonts, tools.decode, out),
      width = (Math.abs(wide) / head.inch) * 72,
      height = (Math.abs(high) / head.inch) * 72,
      gdi = new Gdi(out, words, [perDot, 0, 0, perDot, 0, 0], [96 / 25.4, 96 / 25.4])
    gdi.set({ mode: 8, from: [left, top], size: [wide, high], room: [width / perDot, height / perDot] })
    playWmf(gdi, bytes, head.start)
    gdi.rasters.settle()
    return drawnBy(out, words, { width, height })
  }
  const first = play(head.left, head.top, head.wide, head.high)
  if (head.known) return first
  const boxes = first.marks.flatMap(boxesOf),
    left = Math.min(...boxes.map((b) => b.x)),
    top = Math.min(...boxes.map((b) => b.y)),
    right = Math.max(...boxes.map((b) => b.x + b.width)),
    bottom = Math.max(...boxes.map((b) => b.y + b.height)),
    by = head.inch / 72
  return right > left && bottom > top ? play(left * by, top * by, (right - left) * by, (bottom - top) * by) : first
}
const boxesOf = (mark: Instruction): readonly ReturnType<typeof frameOf>[] =>
  (mark.kind === 'path'
    ? [frameOf(mark.path)]
    : mark.kind === 'picture'
      ? [mark.frame]
      : mark.kind === 'clip' || mark.kind === 'group'
        ? mark.inside.flatMap(boxesOf)
        : []
  ).slice(0, 20_000)
