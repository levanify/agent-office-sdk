import type { Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Line } from '../model/lines.ts'
import type { Alignment, TabStop } from '../model/paragraph-format.ts'
import { styleSaid } from './block-words.ts'

type Aligned = 'left' | 'centre' | 'right' | 'justified' | 'distributed'
const alignments: Readonly<Record<Alignment, Aligned>> = {
  left: 'left',
  center: 'centre',
  right: 'right',
  both: 'justified',
  distribute: 'distributed',
}
const sides = [
  ['above', 'top'],
  ['below', 'bottom'],
  ['left', 'left'],
  ['right', 'right'],
  ['between', 'between'],
] as const
type Edge = Pick<Line, 'width' | 'colour' | 'kind'>
export interface ParagraphFacts {
  readonly style?: string
  readonly align: Aligned
  readonly indent: number
  readonly indentRight?: number
  readonly firstLine: number
  readonly spaceBefore: number
  readonly spaceAfter: number
  readonly lineSpacing: number | { readonly points: number; readonly least?: boolean }
  readonly tabs?: readonly { readonly at: number; readonly align: TabStop['kind']; readonly leader?: string }[]
  readonly fill?: string
  readonly lines?: { readonly [Side in (typeof sides)[number][0]]?: Edge }
  readonly rightToLeft?: boolean
  readonly widowControl?: boolean
  readonly keepWithNext?: boolean
  readonly keepLinesTogether?: boolean
  readonly startOnNewPage?: boolean
}

export function paragraphFacts(doc: DocReader, p: Element): ParagraphFacts {
  const { formatting } = doc,
    look = formatting.paragraph(p),
    style = formatting.sheet.style(formatting.styleOf(p))?.name
  const lines = Object.fromEntries(
    sides.flatMap(([side, name]) => {
      const line = look.borders[name]
      if (line === undefined || line.kind === 'nil' || line.kind === 'none') return []
      return [[side, { width: line.width, colour: line.colour, kind: line.kind }] as const]
    }),
  )
  return {
    ...(style === undefined ? {} : { style: styleSaid(style) }),
    align: alignments[look.align],
    indent: look.left,
    ...(look.right === 0 ? {} : { indentRight: look.right }),
    firstLine: look.first,
    spaceBefore: look.before,
    spaceAfter: look.after,
    lineSpacing:
      look.lineRule === 'auto'
        ? look.line
        : { points: look.line, ...(look.lineRule === 'atLeast' ? { least: true } : {}) },
    ...(look.tabs.length === 0
      ? {}
      : {
          tabs: look.tabs.map(({ at, kind, leader }) => ({
            at,
            align: kind,
            ...(leader === undefined ? {} : { leader }),
          })),
        }),
    ...(look.fill === undefined ? {} : { fill: look.fill }),
    ...(Object.keys(lines).length === 0 ? {} : { lines }),
    ...(look.rightToLeft ? { rightToLeft: true } : {}),
    ...(look.widows ? {} : { widowControl: false }),
    ...(look.keepNext ? { keepWithNext: true } : {}),
    ...(look.keepLines ? { keepLinesTogether: true } : {}),
    ...(look.pageBreakBefore ? { startOnNewPage: true } : {}),
  }
}
