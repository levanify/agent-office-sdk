import { listOf, taking, Amount, lastingText, record } from '@office/core'
import { Schema, SchemaTransformation } from 'effect'
import { rows, type Flow } from './text-flow.ts'
import { Target } from './outline.ts'

const boundary = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(4096)).pipe(
  Schema.decodeTo(Amount),
)
const weight = Schema.Literals(['normal', 'bold'])
export const Ink = lastingText('PdfInk', 7, /^#[a-f0-9]{6}$/)
const style = record({ start: boundary, end: boundary, font: Schema.Literal('Courier'), weight, color: Ink })
export const Styles = listOf(style).check(Schema.isMinLength(1), Schema.isMaxLength(128))
export type Style = typeof style.Type
const change = taking({
  id: Target,
  start: boundary,
  end: boundary,
  font: Schema.String.check(Schema.isMaxLength(80)),
  weight,
  color: Schema.String.pipe(Schema.decodeTo(Ink, SchemaTransformation.toLowerCase())),
})
export const SetTextStyle = record({ ...change.fields, revision: Schema.Natural })
export type SetTextStyle = typeof SetTextStyle.Encoded
interface StyledText {
  readonly text: string
  readonly styles?: readonly Style[] | undefined
}
const plain = (item: Style) => item.weight === 'normal' && item.color === '#000000'
const equal = (a: Style, b: Style) => a.weight === b.weight && a.color === b.color
export function sameStyles(a: StyledText, b: StyledText): boolean {
  const left = a.styles ?? [],
    right = b.styles ?? []
  return (
    left.length === right.length &&
    left.every((item, i) => {
      const other = right[i]
      return other !== undefined && item.start === other.start && item.end === other.end && equal(item, other)
    })
  )
}

export function validStyles({ text, styles }: StyledText): boolean {
  let previous: Style | undefined
  for (const item of styles ?? []) {
    if (
      item.start >= item.end ||
      item.end > text.length ||
      plain(item) ||
      text.slice(item.start, item.end).includes('\n')
    )
      return false
    if (previous !== undefined && (previous.end > item.start || (previous.end === item.start && equal(previous, item))))
      return false
    previous = item
  }
  return true
}

export function overwrite(current: readonly Style[], change: Style): readonly Style[] {
  const next: Style[] = []
  for (const item of current) {
    if (item.end <= change.start || item.start >= change.end) next.push(item)
    else {
      if (item.start < change.start) next.push({ ...item, end: change.start })
      if (item.end > change.end) next.push({ ...item, start: change.end })
    }
  }
  if (!plain(change)) next.push(change)
  const merged: Style[] = []
  for (const item of next.sort((a, b) => a.start - b.start)) {
    const last = merged.at(-1)
    if (last !== undefined && last.end === item.start && equal(last, item))
      merged[merged.length - 1] = { ...last, end: item.end }
    else merged.push(item)
  }
  return merged
}

interface Piece {
  readonly column: number
  readonly text: string
  readonly bold: boolean
  readonly color: string
}
export function pieces(story: StyledText & Flow): readonly (readonly Piece[])[] {
  const { text, styles = [] } = story
  let index = 0
  return rows(story).map(({ start, end }) => {
    const runs: Piece[] = []
    let at = start
    const append = (end: number, style?: Style): void => {
      runs.push({
        column: at - start,
        text: text.slice(at, end),
        bold: style?.weight === 'bold',
        color: style?.color ?? '#000000',
      })
      at = end
    }
    let item = styles[index]
    while (item !== undefined && item.start < end) {
      if (item.start > at) append(item.start)
      append(Math.min(item.end, end), item)
      if (item.end > end) break
      item = styles[++index]
    }
    if (runs.length === 0 || at < end) append(end)
    return runs
  })
}
