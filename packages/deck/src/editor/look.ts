import type { Paragraph, TextRun } from '@office/draw'
import type { BodySettings } from '../model/read-body.ts'
import type { LaidText } from '../layout/shape-text.ts'
import type { ShapePosition } from '../model/position.ts'
import type { ShapeKind } from '../model/shapes.ts'
import type { ShapeSpot, SlidePage } from './page-drawings.ts'
import type { Choice } from './states/choosing.ts'

export interface TextLook {
  readonly font: string
  readonly size: number
  readonly colour: string
  readonly bold: boolean
  readonly italic: boolean
  readonly underline: boolean
  readonly strike: boolean
  readonly raised: 'super' | 'sub' | 'none'
  readonly align: Paragraph['align']
  readonly bullet: string | undefined
  readonly level: number
  readonly spacing: number
  readonly indent: number
  readonly hanging: number
  readonly spaceBefore: number
  readonly spaceAfter: number
  readonly linePoints: number | undefined
}
export interface ChosenShape {
  readonly id: string
  readonly kind: ShapeKind
  readonly name: string
  readonly position: ShapePosition
  readonly writes: boolean
  readonly turns: boolean
  readonly sizes: boolean
  readonly still: boolean
}
export interface Look {
  readonly version: number
  readonly slide: string
  readonly number: number
  readonly slides: number
  readonly chosenSlides: number
  readonly shapes: readonly ChosenShape[]
  readonly cells: Choice['cells']
  readonly writing: boolean
  readonly text: TextLook | undefined
  readonly body: Pick<BodySettings, 'anchor' | 'fit' | 'wrap' | 'insets'> | undefined
  readonly canEdit: boolean
  readonly canSay: boolean
}
export interface TextSpot {
  readonly paragraph: number
  readonly at: number
}

export function runAt(paragraph: Paragraph | undefined, at: number): TextRun | undefined {
  let end = 0
  for (const run of paragraph?.runs ?? []) {
    end += run.text.length
    if (at <= end && run.text !== '') return run
  }
  return paragraph?.runs.at(-1)
}
const levelOf = ({ body }: LaidText, paragraph: number): number => {
  const p = body.children.filter((c) => typeof c !== 'string' && c.name === 'a:p')[paragraph],
    settings = typeof p === 'object' ? p.children.find((c) => typeof c !== 'string' && c.name === 'a:pPr') : undefined
  return typeof settings === 'object' ? Number(settings.attributes['lvl'] ?? 0) + 1 : 1
}
export function textLookOf(text: LaidText | undefined, spot: TextSpot): TextLook | undefined {
  const paragraph = text?.paragraphs[spot.paragraph],
    run = runAt(paragraph, spot.at)
  if (text === undefined || paragraph === undefined) return undefined
  const { font, size } = run ?? paragraph.empty,
    raise = run?.raise ?? 0
  return {
    font: font.family,
    size: Math.round(size * 10) / 10,
    colour: (run?.colour ?? '#000000').toUpperCase(),
    bold: font.bold,
    italic: font.italic,
    underline: run?.underline !== undefined,
    strike: run?.strike !== undefined,
    raised: raise > 0 ? 'super' : raise < 0 ? 'sub' : 'none',
    indent: paragraph.left,
    hanging: -paragraph.first,
    spaceBefore: paragraph.before,
    spaceAfter: paragraph.after,
    linePoints: paragraph.line.kind === 'exactly' ? paragraph.line.value : undefined,
    align: paragraph.align,
    bullet: paragraph.bullet?.text,
    level: levelOf(text, spot.paragraph),
    spacing: paragraph.line.kind === 'percent' ? Math.round(paragraph.line.value) / 100 : 0,
  }
}
export const firstText = (spots: readonly ShapeSpot[], cell: string | undefined): LaidText | undefined => {
  const [only] = spots
  return cell === undefined
    ? (spots.find((s) => s.drawn?.text !== undefined)?.drawn?.text ?? only?.drawn?.cells?.[0]?.text)
    : only?.drawn?.cells?.find((c) => c.place.endsWith(cell))?.text
}
export const chosenSpots = (page: SlidePage | undefined, choice: Choice): readonly ShapeSpot[] =>
  page?.spots.filter((s) => choice.shapes.includes(s.id)) ?? []
export const aboutSpot = ({ id, kind, name, position, writes, turns, sizes, still }: ShapeSpot): ChosenShape => ({
  id,
  kind,
  name,
  position,
  writes,
  turns,
  sizes,
  still,
})
