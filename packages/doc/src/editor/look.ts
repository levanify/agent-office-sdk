import { styleSays } from './style-names.ts'
import type { TextRun } from '@office/draw'
import { textsIn, type SeatedText } from '../layout/draw-strips.ts'
import type { ShownParagraph } from '../layout/shown-paragraph.ts'
import { drawnOffset } from '../layout/shown-paragraph.ts'
import type { DocReader } from '../model/doc.ts'
import { readBlockId } from '../model/ids.ts'
import type { LaidPages } from './page-source.ts'
import type { InTable } from './table-places.ts'

export interface TextLook { readonly font: string; readonly size: number; readonly bold: boolean; readonly italic: boolean; readonly underline: boolean; readonly strike: boolean; readonly raised: 'super' | 'sub' | undefined; readonly capitals: 'all' | 'small' | undefined; readonly spacing: number; readonly colour: string; readonly highlight: string | undefined; readonly link: string | undefined }
export interface ParagraphLook {
  readonly align: 'left' | 'centre' | 'right' | 'justified' | 'distributed'; readonly style: string | undefined; readonly list: 'bullet' | 'numbers' | undefined; readonly level: number; readonly before: number; readonly after: number; readonly line: number | { readonly points: number }
  readonly indent: number; readonly firstLine: number; readonly rightToLeft: boolean; readonly widows: boolean; readonly keepNext: boolean; readonly keepLines: boolean; readonly newPage: boolean; readonly fill: string | undefined; readonly heading: number | undefined
}
export interface Look { readonly version: number; readonly block: string; readonly words: string; readonly text: TextLook; readonly paragraph: ParagraphLook; readonly table: InTable | undefined; readonly where: 'body' | 'edge' | 'note'; readonly section: number; readonly picture: string | undefined; readonly chart: boolean; readonly chosen: boolean; readonly canEdit: boolean; readonly canSay: boolean }

const alignments = { left: 'left', center: 'centre', right: 'right', both: 'justified', distribute: 'distributed' } as const
export const plainLook: Readonly<TextLook> = { font: 'Calibri', size: 11, bold: false, italic: false, underline: false, strike: false, raised: undefined, capitals: undefined, spacing: 0, colour: '#000000', highlight: undefined, link: undefined }

export function stripOf(pages: LaidPages, block: string, page: number): SeatedText | undefined {
  const parts = pages.parts(page)
  if (parts === undefined) return undefined
  for (const seated of textsIn([...parts.body, ...parts.notes, ...parts.header, ...parts.footer])) if (seated.strip.block === block) return seated
  return undefined
}
export function textLookOf({ paragraph: { runs, empty }, segments }: ShownParagraph, at: number, some: boolean): TextLook {
  const drawn = drawnOffset(segments, at), first = segments.find((s) => s.end > s.at)?.from ?? 0, seat = some ? drawn : Math.max(first, drawn - 1)
  let from = 0, found: TextRun | undefined
  for (const run of runs) { if (seat >= from && seat < from + run.text.length) { found = run; break } from += run.text.length }
  const run = found ?? (segments.some((s) => s.end > s.at) ? runs.at(-1) : undefined)
  if (run === undefined) return { ...plainLook, font: empty.font.family, size: empty.size, bold: empty.font.bold, italic: empty.font.italic }
  return { font: run.font.family, size: run.size, bold: run.font.bold, italic: run.font.italic, underline: run.underline !== undefined, strike: run.strike !== undefined, raised: run.raise === undefined ? undefined : run.raise > 0 ? 'super' : 'sub', capitals: run.caps, spacing: run.spacing ?? 0, colour: run.colour, highlight: run.highlight, link: run.link }
}
export function paragraphLookOf(doc: DocReader, block: string, { format, style }: ShownParagraph): ParagraphLook {
  const id = readBlockId(block), label = id === undefined ? undefined : doc.label(id)
  return {
    align: alignments[format.align], style: style === undefined ? undefined : styleSays(doc.formatting.sheet.style(style)?.name ?? style), list: label === undefined ? undefined : /[\p{L}\p{N}]/u.test(label.text) && label.level.format !== 'bullet' ? 'numbers' : 'bullet', level: (format.list?.level ?? 0) + 1, before: format.before, after: format.after,
    line: format.lineRule === 'auto' ? Math.round(format.line * 100) / 100 : { points: format.line }, indent: format.left, firstLine: format.first, rightToLeft: format.rightToLeft, widows: format.widows, keepNext: format.keepNext, keepLines: format.keepLines, newPage: format.pageBreakBefore, fill: format.fill, heading: format.outline === undefined ? undefined : format.outline + 1,
  }
}
