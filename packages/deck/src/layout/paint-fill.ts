import { layoutText, drawText, linearPaint, patternFill, plainParagraph, radialPaint, rectangle, type Frame, type Instruction, type ParagraphCache } from '@office/draw'
import type { DeckReader } from '../model/deck.ts'
import { pictureSize } from '../model/picture-size.ts'
import type { Fill } from '../model/read-fill.ts'

export interface Painting { readonly deck: Pick<DeckReader, 'media'>; readonly cache: ParagraphCache; readonly note: (text: string) => void; readonly of: string }
export const owned = (of: string): { readonly of?: string } => (of === '' ? {} : { of })
const drawable = /^image\/(png|jpe?g|gif|bmp|svg\+xml|webp)$/, mostTiles = 12_000
type Pictured = Extract<Fill, { readonly kind: 'picture' }>

export function labelledFrame(label: string, frame: Frame, { cache, of }: Pick<Painting, 'cache' | 'of'>): readonly Instruction[] {
  const size = Math.min(12, Math.max(5, frame.height / 4)), text = layoutText([plainParagraph([{ text: label, font: { family: 'Arial', bold: false, italic: false }, size, colour: '#595959', of }], { align: 'center' })], { frame: { x: frame.x + 4, y: frame.y, width: Math.max(1, frame.width - 8), height: frame.height }, wrap: true, anchor: 'middle' }, cache)
  return [{ kind: 'path', path: rectangle(frame.x, frame.y, frame.width, frame.height), fill: { kind: 'solid', colour: '#F2F2F2' }, stroke: { colour: '#BFBFBF', width: 0.75 }, ...owned(of) }, ...drawText(text)]
}
function tiled({ media, opacity, tiles }: Pictured, frame: Frame, { deck, of, note }: Painting): readonly Instruction[] {
  const found = media === undefined ? undefined : deck.media(media), size = found === undefined ? undefined : pictureSize(found.bytes)
  if (media === undefined || size === undefined || tiles === undefined) return []
  if (tiles.flip !== 'none') note('Tiles that are mirrored are drawn without mirroring')
  const exact = { width: size.across === 1 ? frame.width : size.width * tiles.across, height: size.down === 1 ? frame.height : size.height * tiles.down }, count = exact.width <= 0 || exact.height <= 0 ? Infinity : frame.width / exact.width * (frame.height / exact.height)
  if (count === Infinity) return [{ kind: 'picture', media, frame, opacity, ...owned(of) }]
  const larger = count > mostTiles ? Math.ceil(Math.sqrt(count / mostTiles)) : 1, width = exact.width * larger, height = exact.height * larger, across = tiles.align.endsWith('r') ? 1 : tiles.align === 't' || tiles.align === 'ctr' || tiles.align === 'b' ? 0.5 : 0, down = tiles.align.startsWith('b') ? 1 : ['l', 'ctr', 'r'].includes(tiles.align) ? 0.5 : 0
  if (larger > 1) note('A fill of very many small tiles is drawn with larger tiles')
  const wrapped = (start: number, step: number, edge: number): number => { const back = (start - edge) % step; return edge + (back > 0 ? back - step : back) }
  const left = wrapped(frame.x + tiles.x + (frame.width - width) * across, width, frame.x), top = wrapped(frame.y + tiles.y + (frame.height - height) * down, height, frame.y), out: Instruction[] = []
  for (let y = top; y < frame.y + frame.height; y += height) for (let x = left; x < frame.x + frame.width; x += width) out.push({ kind: 'picture', media, frame: { x, y, width, height }, opacity, ...owned(of) })
  return out
}
export function picture(fill: Pictured, path: string | undefined, frame: Frame, painting: Painting): readonly Instruction[] {
  const { deck, note, of } = painting, found = fill.media === undefined ? undefined : deck.media(fill.media)
  fill.notes.forEach(note)
  if (fill.media === undefined || found === undefined || !drawable.test(found.type)) {
    const kind = found === undefined ? '' : ` (${found.type.replace(/^image\/(x-)?/, '').toUpperCase()})`
    if (found !== undefined) note(`A picture in the format${kind} cannot be drawn, and a frame stands in its place`)
    return labelledFrame(`Picture${kind}`, frame, painting)
  }
  const { crop, inset, opacity } = fill, inner = { x: frame.x + inset.left * frame.width, y: frame.y + inset.top * frame.height, width: frame.width * (1 - inset.left - inset.right), height: frame.height * (1 - inset.top - inset.bottom) }
  const cropped = crop.left !== 0 || crop.top !== 0 || crop.right !== 0 || crop.bottom !== 0
  const inside = fill.tiles === undefined ? [{ kind: 'picture', media: fill.media, frame: inner, ...(cropped ? { crop } : {}), ...(opacity === 1 ? {} : { opacity }), ...owned(of) } as const] : tiled(fill, frame, painting)
  return path === undefined ? inside : [{ kind: 'clip', path, inside }]
}
export function filled(path: string, frame: Frame, fill: Fill, rotation: number, painting: Painting): readonly Instruction[] {
  const { of } = painting
  switch (fill.kind) {
    case 'none': return []
    case 'solid': return [{ kind: 'path', path, fill: { kind: 'solid', colour: fill.ink.colour, ...(fill.ink.opacity === 1 ? {} : { opacity: fill.ink.opacity }) }, ...owned(of) }]
    case 'gradient': {
      if (fill.shape === 'rect' || fill.shape === 'shape') painting.note('A gradient that follows the shape is drawn as a round one')
      const stops = fill.stops, paint = fill.shape === 'line' ? linearPaint(frame, fill.angle - (fill.turns ? 0 : rotation), stops, fill.scaled) : radialPaint(frame, fill.centre, stops)
      return [{ kind: 'path', path, fill: paint, ...owned(of) }]
    }
    case 'pattern': return patternFill(fill.name, path, frame, { fore: fill.fore.colour, back: fill.back.colour, opacity: fill.fore.opacity })
    case 'picture': return picture(fill, path, frame, painting)
  }
}
