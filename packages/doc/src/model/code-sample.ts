import { taking, refuse } from '@office/core'
import { child, element, elementsOf, withChildren, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { readSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import { withParagraphStyle, withTextStyle } from './style-input.ts'
import type { Invalid, TextPlace } from './targets.ts'
import { runOf } from './text-changes.ts'
import type { Theme } from './theme.ts'

export const CodeSample = taking({
  source: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200_000)),
  language: Schema.Literals(['plain', 'json']),
  theme: Schema.Literals(['light', 'dark']),
}).annotate({
  description: 'Replace one whole plain paragraph with a literal source sample. Keep newlines inside the paragraph',
})
export type Sample = typeof CodeSample.Type
const palettes = {
  light: {
    fill: '#F6F8FA',
    plain: '#20262D',
    key: '#074C92',
    string: '#176439',
    number: '#7739A4',
    literal: '#A43300',
  },
  dark: { fill: '#20262D', plain: '#F6F8FA', key: '#8EC9FF', string: '#87E6A3', number: '#CBB5FF', literal: '#FFB885' },
} as const
export function sampleOf(doc: DocReader, paragraph: Element): Sample {
  const fill = doc.formatting.paragraph(paragraph).fill?.toUpperCase()
  const theme = fill === palettes.dark.fill ? 'dark' : 'light'
  const palette = palettes[theme]
  const inline = doc.inline(paragraph)
  const ink: readonly string[] = [palette.key, palette.string, palette.number, palette.literal]
  const marked =
    fill === palette.fill &&
    inline.pieces.some(({ run }) => {
      if (run === undefined) return false
      const style = doc.formatting.run(run, paragraph)
      return style.font === 'Liberation Mono' && ink.includes(style.colour?.toUpperCase() ?? '')
    })
  return { source: inline.text.replaceAll('\v', '\n'), theme, language: marked ? 'json' : 'plain' }
}
interface Token {
  readonly kind: 'key' | 'string' | 'number' | 'literal'
  readonly from: number
  readonly to: number
}

function* tokens(text: string): Generator<Token> {
  let at = 0
  while (at < text.length) {
    const from = at,
      next = text.charAt(at++)
    if (next === '"') {
      while (at < text.length && text.charAt(at) !== '\n') {
        const value = text.charAt(at++)
        if (value === '"') break
        if (value === '\\' && at < text.length && text.charAt(at) !== '\n') at++
      }
      let after = at
      while (/\s/.test(text.charAt(after))) after++
      yield { from, to: at, kind: text.charAt(after) === ':' ? 'key' : 'string' }
    } else if (/[0-9-]/.test(next)) {
      while (/[0-9.eE+-]/.test(text.charAt(at))) at++
      yield { from, to: at, kind: 'number' }
    } else if (/[A-Za-z]/.test(next)) {
      while (/[A-Za-z]/.test(text.charAt(at))) at++
      const word = text.slice(from, at)
      if (word === 'true' || word === 'false' || word === 'null') yield { from, to: at, kind: 'literal' }
    }
  }
}
function plainParagraph(p: Element): boolean {
  return elementsOf(p).every(
    (item) =>
      item.name === 'w:pPr' ||
      (item.name === 'w:r' &&
        elementsOf(item).every(
          (part) =>
            part.name === 'w:t' ||
            part.name === 'w:tab' ||
            part.name === 'w:cr' ||
            (part.name === 'w:br' && (part.attributes['w:type'] ?? 'textWrapping') === 'textWrapping') ||
            (part.name === 'w:rPr' && child(part, 'w:rPrChange') === undefined),
        )),
  )
}
export function codeParagraph(doc: DocReader, place: TextPlace, sample: Sample, theme: Theme): Element | Invalid {
  const { holder, id } = place,
    { comments, sources, links } = doc.margin
  if (
    holder.name !== 'w:p' ||
    doc.blockAt(id) === undefined ||
    place.words !== undefined ||
    !plainParagraph(holder) ||
    [...comments, ...sources, ...links].some((item) => readSpot(item.at)?.block === id)
  )
    return refuse('invalid', 'Choose one plain body paragraph without fields, anchors, links or review changes')
  const text = sample.source.replaceAll(/\r\n?/g, '\n')
  if (!text.isWellFormed() || /[\uFFFC\uFFFE\uFFFF]|(?![\t\n])\p{Cc}/u.test(text))
    return refuse('invalid', 'Use complete text with tabs and line breaks')
  const palette = palettes[sample.theme],
    runs: Element[] = []
  const append = (part: string, colour: string): void => {
    if (part !== '')
      runs.push(
        runOf(
          part.replaceAll('\n', '\v'),
          withTextStyle(element('w:rPr'), { font: 'Liberation Mono', colour, language: 'x-none' }, theme),
        ),
      )
  }
  let start = 0
  if (sample.language === 'json')
    for (const token of tokens(text)) {
      append(text.slice(start, token.from), palette.plain)
      append(text.slice(token.from, token.to), palette[token.kind])
      if (runs.length > 2_000 || (runs.length === 2_000 && token.to < text.length))
        return refuse('invalid', 'Use plain source formatting for more than 2,000 runs')
      start = token.to
    }
  append(text.slice(start), palette.plain)
  const props = withParagraphStyle(child(holder, 'w:pPr') ?? element('w:pPr'), { fill: palette.fill }, theme)
  return withChildren(holder, [props, ...runs])
}
