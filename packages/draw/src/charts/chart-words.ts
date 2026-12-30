import { attribute, child, childrenOf, elementsOf, numberAt, shareAt, textOf, type Element } from '@office/ooxml'
import type { FontBook } from '../fonts/font-book.ts'
import type { Instruction } from '../model/drawing.ts'
import { ParagraphCache } from '../text/lay-paragraph.ts'
import { drawText, layoutText, type TextLayout } from '../text/lay-text.ts'
import { plainParagraph, type Paragraph, type TextRun } from '../text/paragraph.ts'
import { cosine, sine, turned } from '../layout/turning.ts'
import { turnOf } from './looks.ts'
import { childFill, shadeOf, themeShade, type ChartTheme } from './theme-colours.ts'

export interface WordStyle {
  readonly family: string
  readonly bold: boolean
  readonly italic: boolean
  readonly size: number
  readonly colour: string
  readonly opacity: number
  readonly turned: number | undefined
  readonly raise?: number | undefined
  readonly underlined: boolean
}
export interface Written {
  readonly paragraphs: readonly Paragraph[]
  readonly width: number
  readonly height: number
}
export type Side = 'start' | 'middle' | 'end'
const part = { start: 0, middle: 0.5, end: 1 } as const

export class ChartWords {
  readonly #cache: ParagraphCache
  readonly #theme: ChartTheme
  readonly #notes = new Set<string>()
  readonly base: WordStyle
  constructor(fonts: FontBook, theme: ChartTheme, words: Element | undefined) {
    this.#cache = new ParagraphCache(fonts)
    this.#theme = theme
    this.base = this.style(words, {
      family: theme.body,
      bold: false,
      italic: false,
      size: 10,
      colour: themeShade('tx1', theme).colour,
      opacity: 1,
      turned: undefined,
      underlined: false,
    })
  }
  get notes(): readonly string[] {
    return [...this.#notes]
  }
  #run(e: Element | undefined, from: WordStyle): WordStyle {
    const face = attribute(child(e, 'a:latin'), 'typeface'),
      fill = childFill(e),
      shade =
        fill?.name === 'a:noFill'
          ? undefined
          : shadeOf(fill?.name === 'a:gradFill' ? child(child(fill, 'a:gsLst'), 'a:gs') : fill, this.#theme),
      bold = attribute(e, 'b'),
      italic = attribute(e, 'i')
    return {
      ...from,
      family:
        face === undefined
          ? from.family
          : face.startsWith('+mj')
            ? this.#theme.heading
            : face.startsWith('+mn')
              ? this.#theme.body
              : face,
      size: (numberAt(e, 'sz') ?? from.size * 100) / 100,
      bold: bold === undefined ? from.bold : bold === '1' || bold === 'true',
      italic: italic === undefined ? from.italic : italic === '1' || italic === 'true',
      raise: shareAt(e, 'baseline') ?? from.raise,
      colour: shade?.colour ?? from.colour,
      opacity: shade?.opacity ?? from.opacity,
      underlined: attribute(e, 'u') === undefined ? from.underlined : attribute(e, 'u') !== 'none',
    }
  }
  style(words: Element | undefined, from: WordStyle = this.base): WordStyle {
    return words === undefined
      ? from
      : {
          ...this.#run(child(child(child(words, 'a:p'), 'a:pPr'), 'a:defRPr'), from),
          turned: turnOf(words) ?? from.turned,
        }
  }
  #asRun(text: string, s: WordStyle): TextRun {
    return {
      text,
      font: { family: s.family, bold: s.bold, italic: s.italic },
      size: s.size,
      raise: s.raise,
      colour: s.colour,
      opacity: s.opacity,
      ...(s.underlined ? ({ underline: 'single' } as const) : {}),
    }
  }
  write(text: string, s: WordStyle, width?: number, align: 'left' | 'center' | 'right' = 'center'): Written {
    return this.#measured(
      text.split('\n').map((line) => plainParagraph([this.#asRun(line, s)], { align })),
      width,
    )
  }
  rich(rich: Element, from: WordStyle, width?: number, texts?: (field: string, shown: string) => string): Written {
    const paragraphs = childrenOf(rich, 'a:p').map((p) => {
      const pPr = child(p, 'a:pPr'),
        own = this.#run(child(pPr, 'a:defRPr'), from),
        side = attribute(pPr, 'algn'),
        runs = elementsOf(p).flatMap((r): readonly TextRun[] => {
          if (r.name === 'a:br') return [this.#asRun('\n', own)]
          if (r.name !== 'a:r' && r.name !== 'a:fld') return []
          const said = textOf(child(r, 'a:t')),
            text = r.name === 'a:fld' && texts !== undefined ? texts(attribute(r, 'type') ?? '', said) : said
          return [this.#asRun(text, this.#run(child(r, 'a:rPr'), own))]
        })
      return plainParagraph(runs.length === 0 ? [this.#asRun('', own)] : runs, {
        align: side === 'l' ? 'left' : side === 'r' ? 'right' : 'center',
      })
    })
    return this.#measured(paragraphs, width)
  }
  #lay(paragraphs: readonly Paragraph[], width: number | undefined, x = 0, y = 0): TextLayout {
    return layoutText(
      paragraphs,
      { frame: { x, y, width: width ?? 0, height: 0 }, wrap: width !== undefined, anchor: 'top' },
      this.#cache,
    )
  }
  #measured(paragraphs: readonly Paragraph[], limit: number | undefined): Written {
    const free = this.#lay(paragraphs, undefined)
    for (const note of free.notExact) this.#notes.add(note)
    if (limit === undefined || free.width <= limit) return { paragraphs, width: free.width, height: free.height }
    const tight = this.#lay(paragraphs, limit)
    return { paragraphs, width: limit, height: tight.height }
  }
  put(written: Written, x: number, y: number, across: Side, down: Side, turn = 0): readonly Instruction[] {
    const { width, height, paragraphs } = written
    if (turn === 0)
      return drawText(this.#lay(paragraphs, width + 0.01, x - width * part[across], y - height * part[down]))
    return [
      {
        kind: 'group',
        matrix: turned(turn, x, y),
        inside: drawText(this.#lay(paragraphs, width + 0.01, x - width * part[across], y - height * part[down])),
      },
    ]
  }
}
export const reach = (w: Written, turn: number): { readonly width: number; readonly height: number } => {
  const c = Math.abs(cosine(turn)),
    s = Math.abs(sine(turn))
  return { width: w.width * c + w.height * s, height: w.width * s + w.height * c }
}
