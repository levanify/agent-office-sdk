import { plainParagraph, type Paragraph, type TextRun } from '@office/draw'
import type { Cell } from '../model/cell.ts'
import type { CellContent } from './cell-content.ts'
import type { CellLook, CellLooks } from './cell-looks.ts'

export interface HowToWrite { readonly wrap: boolean; readonly align: Paragraph['align']; readonly scale: number; readonly colour: string | undefined; readonly of: string | undefined }

export function paragraphsOf(cell: Cell, { kind, shown }: CellContent, looks: CellLooks, look: CellLook, how: HowToWrite): readonly Paragraph[] {
  const runs = cell.rich !== undefined && kind === 'text' && cell.formula === undefined ? cell.rich.map(({ text, font }) => ({ ...looks.changedRun(look, font), text })) : spaced(how.wrap ? shown.text : shown.text.replace(/(?<! ) +$/, (spaces) => '\u00a0'.repeat(spaces.length)), shown.skips, looks, look)
  const dressed = runs.map((run): TextRun => ({ ...run, size: run.size * how.scale, ...(how.colour === undefined ? {} : { colour: how.colour }), of: how.of }))
  return split(dressed, how.wrap).map((line) => plainParagraph(line, {
    align: how.align, empty: { font: look.font, size: look.size * how.scale }, line: { kind: 'at_least', value: look.line * how.scale }, rightToLeft: false,
  }))
}
function spaced(text: string, skips: CellContent['shown']['skips'], looks: CellLooks, look: CellLook): readonly TextRun[] {
  const runs: TextRun[] = []
  let from = 0
  for (const { at, like } of skips) {
    if (at > from) runs.push({ ...look.run, text: text.slice(from, at) })
    runs.push({ ...look.run, text: '\u00a0', spacing: (looks.fonts.width(like, look.font) - looks.fonts.width(' ', look.font)) * look.size })
    from = at + 1
  }
  if (from < text.length) runs.push({ ...look.run, text: text.slice(from) })
  return runs
}
function split(runs: readonly TextRun[], wrap: boolean): readonly (readonly TextRun[])[] {
  if (!runs.some((run) => /[\r\n]/.test(run.text))) return [runs]
  if (!wrap) return [runs.map((run) => ({ ...run, text: run.text.replace(/\r\n?|\n/g, '') }))]
  const lines: TextRun[][] = [[]]
  for (const run of runs) run.text.split(/\r\n?|\n/).forEach((text, i) => {
    if (i > 0) lines.push([])
    if (text !== '') lines.at(-1)?.push({ ...run, text })
  })
  return lines
}
