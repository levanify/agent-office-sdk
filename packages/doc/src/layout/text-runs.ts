import type { TextRun } from '@office/draw'
import { textBackground, type RunFormat } from '../model/run-format.ts'
import { isDark } from './ink.ts'

const scriptsIn = (text: string) =>
  text.matchAll(/([\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]+)|([\u0590-\u08FF]+)/g)
const underlines: ReadonlyMap<string, NonNullable<TextRun['underline']>> = new Map<
  string,
  NonNullable<TextRun['underline']>
>([
  ['double', 'double'],
  ['thick', 'heavy'],
  ['dotted', 'dotted'],
  ['dottedHeavy', 'dotted'],
  ['dash', 'dashed'],
  ['dashedHeavy', 'dashed'],
  ['dashLong', 'dashed'],
  ['dashLongHeavy', 'dashed'],
  ['dotDash', 'dashed'],
  ['dashDotHeavy', 'dashed'],
  ['dotDotDash', 'dashed'],
  ['dashDotDotHeavy', 'dashed'],
  ['wave', 'wavy'],
  ['wavyHeavy', 'wavy'],
  ['wavyDouble', 'wavy'],
])
interface More {
  readonly link: string | undefined
  readonly box: TextRun['box']
  readonly note: (why: string) => void
}

export function textRuns(
  text: string,
  look: RunFormat,
  on: string | undefined,
  { link, box, note }: More,
): readonly TextRun[] {
  const behind = textBackground(look)
  const run = (part: string, family: string): TextRun => ({
    text: part,
    language: look.language,
    font: { family, bold: look.bold, italic: look.italic },
    size: look.size,
    colour: look.colour ?? (isDark(behind ?? on) ? '#FFFFFF' : '#000000'),
    link,
    box,
    underline: look.underline === undefined ? undefined : (underlines.get(look.underline) ?? 'single'),
    strike: look.doubleStrike ? 'double' : look.strike ? 'single' : undefined,
    raise: look.raised === undefined ? undefined : look.raised === 'superscript' ? 0.33 : -0.14,
    spacing: look.spacing === 0 ? undefined : look.spacing,
    caps: look.caps ? 'all' : look.smallCaps ? 'small' : undefined,
    highlight: behind,
    kerning: look.kerning !== undefined && look.kerning > 0 && look.size >= look.kerning,
  })
  if (look.position !== 0) note('Text that is moved up or down by a distance is drawn on its line')
  if (look.stretch !== 1) note('Text with stretched or squeezed letters is drawn with usual letters')
  if (look.box !== undefined) note('A box around some words is not drawn')
  const out: TextRun[] = []
  let from = 0
  for (const found of scriptsIn(text)) {
    if (found.index > from) out.push(run(text.slice(from, found.index), look.font))
    out.push(run(found[0], found[1] === undefined ? look.complexFont : look.eastAsianFont))
    from = found.index + found[0].length
  }
  if (from < text.length) out.push(run(text.slice(from), look.font))
  return out
}
