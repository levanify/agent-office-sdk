import type { Frame } from '../../model/drawing.ts'
import { caretAt, placeAt, selectionFrames, type TextPlace } from '../../text/caret.ts'
import type { TextLayout } from '../../text/lay-text.ts'
import type { Spot } from '../states/writing.ts'
import type { CaretPicture, WrittenText } from './written-text.ts'

export interface LaidText { readonly page: number; readonly layout: TextLayout; readonly paragraphs: readonly { readonly block: string; readonly text: string }[]; readonly height?: number }
export function writtenIn({ page, layout, paragraphs, height = 400 }: LaidText): WrittenText {
  const numbers = new Map(paragraphs.map(({ block }, i) => [block, i])), [top] = paragraphs, last = paragraphs.at(-1)
  const placed = ({ block, at }: Spot): TextPlace => ({ paragraph: numbers.get(block) ?? 0, at })
  const caretHere = (spot: Spot): (CaretPicture & { readonly line: number }) | undefined => { const found = caretAt(layout, placed(spot), spot.endOfLine === true); return found === undefined ? undefined : { page, x: found.x, y: found.top, height: found.height, line: found.line } }
  const spotAt = (x: number, y: number): Spot | undefined => {
    const found = placeAt(layout, x, y), block = paragraphs[found.paragraph]?.block
    if (block === undefined) return undefined
    const starts = layout.lines.find((l) => l.paragraph === found.paragraph && l.line.from === found.at && l.line.from > 0)
    return starts !== undefined && y < starts.top ? { block, at: found.at, endOfLine: true } : { block, at: found.at }
  }
  return {
    textOf: (block) => paragraphs[numbers.get(block) ?? -1]?.text, beside: (block, by) => paragraphs[(numbers.get(block) ?? -2) + by]?.block, ends: (block) => ({ first: top?.block ?? block, last: last?.block ?? block }),
    order: (a, b) => (numbers.get(a) ?? 0) - (numbers.get(b) ?? 0), rightToLeft: (block) => layout.lines.find((l) => l.paragraph === numbers.get(block))?.laid.paragraph.rightToLeft === true,
    caretOf: caretHere, spotAt: ({ x, y }) => spotAt(x, y),
    framesOf: (from, to) => selectionFrames(layout, placed(from), placed(to)).map((frame: Frame) => ({ page, frame })),
    lineOf: (spot) => { const line = layout.lines[caretHere(spot)?.line ?? -1]?.line; return { from: line?.from ?? 0, to: line?.to ?? 0 } },
    upright: (from, x, by, how) => {
      const caret = caretHere(from), here = caret === undefined ? undefined : layout.lines[caret.line]
      if (caret === undefined || here === undefined) return undefined
      const next = how === 'line' ? layout.lines[caret.line + by] : by < 0 ? layout.lines.find((l) => l.top + l.line.height > here.top - height) : layout.lines.findLast((l) => l.top < here.top + height)
      return next === undefined || next === here ? undefined : spotAt(x, next.top + next.line.height / 2)
    },
  }
}
