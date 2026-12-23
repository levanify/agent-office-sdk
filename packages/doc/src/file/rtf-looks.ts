import type { Line } from '../model/lines.ts'
import type { ParagraphFormat } from '../model/paragraph-format.ts'
import { textBackground, type RunFormat } from '../model/run-format.ts'
import { twip, type RtfTables } from './rtf-text.ts'

const underlines: ReadonlyMap<string, string> = new Map([
  ['double', '\\uldb'],
  ['thick', '\\ulth'],
  ['dotted', '\\uld'],
  ['dash', '\\uldash'],
  ['dashLong', '\\ulldash'],
  ['dotDash', '\\uldashd'],
  ['dotDotDash', '\\uldashdd'],
  ['wave', '\\ulwave'],
  ['words', '\\ulw'],
])
export function rtfRun(look: RunFormat, tables: RtfTables): string {
  const back = textBackground(look),
    { underline } = look
  return [
    `\\f${tables.font(look.font)}\\fs${Math.round(look.size * 2)}`,
    look.bold ? '\\b' : '',
    look.italic ? '\\i' : '',
    underline === undefined ? '' : (underlines.get(underline) ?? '\\ul'),
    look.underlineColour === undefined ? '' : `\\ulc${tables.colour(look.underlineColour)}`,
    look.doubleStrike ? '\\striked1' : look.strike ? '\\strike' : '',
    look.colour === undefined ? '' : `\\cf${tables.colour(look.colour)}`,
    back === undefined ? '' : `\\chshdng0\\chcbpat${tables.colour(back)}`,
    look.raised === undefined ? '' : look.raised === 'superscript' ? '\\super' : '\\sub',
    look.caps ? '\\caps' : '',
    look.smallCaps ? '\\scaps' : '',
    look.spacing === 0 ? '' : `\\expndtw${twip(look.spacing)}`,
  ].join('')
}
const strokes: ReadonlyMap<string, string> = new Map([
  ['double', 'db'],
  ['dotted', 'dot'],
  ['dashed', 'dash'],
  ['dashSmallGap', 'dashsm'],
  ['inset', 'inset'],
  ['outset', 'outset'],
])
export const rtfLine = (word: string, line: Line | undefined, tables: RtfTables): string =>
  line === undefined || line.kind === 'nil' || line.kind === 'none'
    ? ''
    : `\\${word}\\brdr${strokes.get(line.kind) ?? 's'}\\brdrw${Math.min(75, twip(line.width))}\\brdrcf${tables.colour(line.colour)}`
const alignments = { left: '\\ql', center: '\\qc', right: '\\qr', both: '\\qj', distribute: '\\qd' } as const
const mirrored = { ...alignments, left: '\\qr', right: '\\ql' } as const
const stops = { left: '', center: '\\tqc', right: '\\tqr', decimal: '\\tqdec', bar: '' } as const
const leaders: ReadonlyMap<string, string> = new Map([
  ['dot', '\\tldot'],
  ['middleDot', '\\tlmdot'],
  ['hyphen', '\\tlhyph'],
  ['underscore', '\\tlul'],
])
export function rtfParagraph(format: ParagraphFormat, startsPage: boolean, tables: RtfTables): string {
  const { line, lineRule, borders } = format
  const spaced =
    lineRule === 'auto'
      ? `\\sl${Math.round(line * 240)}\\slmult1`
      : `\\sl${lineRule === 'exact' ? -twip(line) : twip(line)}\\slmult0`
  const edge = (word: string, side: Line | undefined): string => {
    const drawn = rtfLine(word, side, tables)
    return drawn === '' || side === undefined ? '' : `${drawn}\\brsp${twip(side.space)}`
  }
  return [
    format.rightToLeft ? `\\rtlpar${mirrored[format.align]}` : `\\ltrpar${alignments[format.align]}`,
    `\\li${twip(format.left)}\\ri${twip(format.right)}\\fi${twip(format.first)}`,
    `\\sb${twip(format.before)}\\sa${twip(format.after)}`,
    line > 0 ? spaced : '',
    format.contextual ? '\\contextualspace' : '',
    format.keepNext ? '\\keepn' : '',
    format.keepLines ? '\\keep' : '',
    format.widows ? '\\widctlpar' : '\\nowidctlpar',
    startsPage ? '\\pagebb' : '',
    format.outline === undefined ? '' : `\\outlinelevel${format.outline}`,
    edge('brdrt', borders.top),
    edge('brdrl', borders.left),
    edge('brdrb', borders.bottom),
    edge('brdrr', borders.right),
    format.fill === undefined ? '' : `\\cbpat${tables.colour(format.fill)}`,
    ...format.tabs.map(({ at, kind, leader }) =>
      kind === 'bar' ? `\\tb${twip(at)}` : `${stops[kind]}${leaders.get(leader ?? '') ?? ''}\\tx${twip(at)}`,
    ),
  ].join('')
}
