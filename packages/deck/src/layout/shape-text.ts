import { baseline, pathText, type Baseline } from './text-path.ts'
import {
  fullSize,
  layoutText,
  rectangle,
  scaleToFit,
  type Frame,
  type Instruction,
  type Matrix,
  type Paragraph,
  type ParagraphCache,
  type TextLayout,
  type TextScale,
} from '@office/draw'
import { child, element, elementsOf, type Element } from '@office/ooxml'
import type { Chain, Surroundings } from '../model/inherit.ts'
import { transformOf } from '../model/position.ts'
import { bodySettingsIn, changedText, readBody, type BodySettings } from '../model/read-body.ts'
import { styleOf } from '../model/read-look.ts'
import { styleLayers } from '../model/text-layers.ts'
import { paragraphsFor, type TextAround } from './paragraphs.ts'

export interface LaidText {
  readonly body: Element
  readonly paragraphs: readonly Paragraph[]
  readonly curve?: Baseline | undefined
  readonly layout: TextLayout
  readonly scale: TextScale
  readonly settings: BodySettings
  readonly frame: Frame
  readonly matrix: Matrix
}

export function fontStyle(
  reference: Element | undefined,
  more: Readonly<Record<string, string | undefined>> = {},
  colour?: Element,
): Element | undefined {
  const index = reference?.attributes['idx'],
    own = colour ?? (reference === undefined ? undefined : elementsOf(reference)[0]),
    face = index === 'major' ? '+mj-lt' : index === 'minor' ? '+mn-lt' : undefined
  return reference === undefined && colour === undefined && Object.keys(more).length === 0
    ? undefined
    : element('a:defRPr', more, [
        own === undefined ? undefined : element('a:solidFill', {}, [own]),
        face === undefined ? undefined : element('a:latin', { typeface: face }),
      ])
}
export interface TextWork {
  readonly chain: Chain
  readonly shape: Element
  readonly around: Surroundings
  readonly text: TextAround
  readonly cache: ParagraphCache
}
export interface ReadyText {
  readonly body: Element
  readonly paragraphs: readonly Paragraph[]
  readonly settings: BodySettings
}
export function readyText({ chain, shape, around, text }: TextWork): ReadyText | undefined {
  const body = child(shape, 'p:txBody')
  if (body === undefined) return undefined
  const paragraphs = paragraphsFor(
    body,
    styleLayers(around, shape, fontStyle(child(styleOf(chain), 'a:fontRef'))),
    text,
  )
  const settings = readBody(bodySettingsIn(chain))
  return {
    body,
    paragraphs,
    settings: { ...settings, changed: settings.changed || transformOf(shape)?.attributes[changedText] === '1' },
  }
}
export const hasWords = (paragraphs: readonly Paragraph[]): boolean =>
  paragraphs.some((p) => p.runs.some((r) => r.text !== ''))
export function innerFrame(frame: Frame, { insets }: Pick<BodySettings, 'insets'>): Frame {
  const width = Math.max(1, frame.width - insets.left - insets.right),
    height = Math.max(0, frame.height - insets.top - insets.bottom)
  return { x: frame.x + insets.left, y: frame.y + insets.top, width, height }
}
export const boxFor = (frame: Frame, s: BodySettings, scale: TextScale = fullSize) => ({
  frame: innerFrame(frame, s),
  wrap: s.wrap,
  anchor: s.anchor,
  centred: s.centred,
  turn: s.turn,
  columns: s.columns,
  scale,
})
function shrinkScale({ settings, paragraphs }: ReadyText, frame: Frame, cache: ParagraphCache): TextScale {
  if (settings.fit !== 'shrink') return fullSize
  if (!settings.changed) return settings.scale
  const box = boxFor(frame, settings),
    suggested = scaleToFit(paragraphs, box, cache.fonts)
  let floor = 0.25
  if (settings.minFont !== undefined) {
    let smallest = Infinity
    for (const paragraph of paragraphs)
      for (const run of paragraph.runs) if (run.text !== '') smallest = Math.min(smallest, run.size)
    floor = Math.min(1, Math.ceil((settings.minFont / smallest) * 100000) / 100000)
  }
  if (suggested.font < floor) return { ...suggested, font: floor }
  if (settings.wrap && suggested.font > 0.25) return suggested
  const width = columnWidth(box.frame, settings)
  const fits = (font: number) => {
    const layout = layoutText(paragraphs, { ...box, scale: { ...suggested, font } }, cache)
    return layout.overflow < 0.01 && (settings.wrap || layout.width < width + 0.01)
  }
  if (suggested.font === floor || fits(suggested.font)) return suggested
  let low = Math.round(floor * 100000),
    high = Math.round(suggested.font * 100000)
  while (high - low > 1) {
    const mid = Math.floor((high + low) / 2)
    if (fits(mid / 100000)) low = mid
    else high = mid
  }
  return { ...suggested, font: low / 100000 }
}
export function layReady(
  ready: ReadyText,
  frame: Frame,
  matrix: Matrix,
  { cache, text }: Pick<TextWork, 'cache' | 'text'>,
): LaidText {
  const { settings, paragraphs } = ready,
    scale = shrinkScale(ready, frame, cache)
  const layout = layoutText(paragraphs, boxFor(frame, settings, scale), cache)
  layout.notExact.forEach(text.note)
  if (settings.stacked) text.note('Text with upright letters in a column is drawn turned')
  const { warp } = settings
  const curve =
    warp !== undefined && warp !== 'none' && 'preset' in warp
      ? baseline(warp, innerFrame(frame, settings), layout, settings.anchor)
      : undefined
  if (warp !== undefined && warp !== 'none' && !curve) text.note('This text path is preserved but displayed straight')
  return { ...ready, layout, scale, frame, matrix, curve }
}
export function grownHeight(ready: ReadyText, width: number, cache: ParagraphCache): number {
  const { insets } = ready.settings,
    layout = layoutText(ready.paragraphs, boxFor({ x: 0, y: 0, width, height: 0 }, ready.settings), cache),
    turned = ready.settings.turn !== 0
  return (turned ? layout.width : layout.height) + insets.top + insets.bottom
}
function columnWidth(inner: Frame, settings: BodySettings) {
  const { count, gap } = settings.columns
  return ((settings.turn === 0 ? inner.width : inner.height) - gap * (count - 1)) / count
}
export function textExcess({ layout, settings, frame }: LaidText) {
  const across = settings.wrap ? 0 : Math.max(0, layout.width - columnWidth(innerFrame(frame, settings), settings))
  return settings.turn === 0 ? { width: across, height: layout.overflow } : { width: layout.overflow, height: across }
}
export function drawnText(text: LaidText): readonly Instruction[] {
  const { layout, settings, frame } = text,
    inside = pathText(layout, text.curve)
  if (!settings.cut && settings.cutSides !== true) return inside
  const excess = textExcess(text),
    clipX = settings.cutSides === true && excess.width > 0,
    clipY = settings.cut && excess.height > 0
  if (!clipX && !clipY) return inside
  const inner = innerFrame(frame, settings)
  const x = clipX ? 0 : excess.width,
    y = clipY ? 0 : excess.height
  return [
    { kind: 'clip', path: rectangle(inner.x - x, inner.y - y, inner.width + 2 * x, inner.height + 2 * y), inside },
  ]
}
