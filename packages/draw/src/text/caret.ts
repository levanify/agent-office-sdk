import type { Frame } from '../model/drawing.ts'
import { advanceAt, placeItems } from './lay-paragraph.ts'
import type { PlacedLine, TextLayout } from './lay-text.ts'

export interface TextPlace {
  readonly paragraph: number
  readonly at: number
}
export interface Caret {
  readonly x: number
  readonly top: number
  readonly height: number
  readonly line: number
}

export function caretAt(layout: TextLayout, place: TextPlace, before = false): Caret | undefined {
  let line = -1
  layout.lines.forEach((l, i) => {
    if (
      l.paragraph === place.paragraph &&
      (line < 0 || l.line.from < place.at || (l.line.from === place.at && !before))
    )
      line = i
  })
  const found = layout.lines[line]
  if (found === undefined) return undefined
  const x = found.left + offsetIn(found, place.at)
  return {
    x,
    top: found.top + found.line.baseline - found.line.ascent + (layout.baseline?.(x) ?? 0),
    height: found.line.ascent + found.line.descent,
    line,
  }
}
function offsetIn({ laid, line }: PlacedLine, at: number): number {
  const items = placeItems(laid, line),
    holder = items.find((i) => at >= i.from && at < i.to),
    end = items.reduce((most, i) => Math.max(most, i.x + i.width), line.x)
  if (holder === undefined) {
    const last = items.find((i) => i.to === line.shownTo)
    if (last === undefined) return line.x
    const spaces = last.level % 2 === 1 ? 0 : sumOf({ laid, line }, line.shownTo, Math.min(at, line.to))
    return last.level % 2 === 1 ? last.x : (laid.paragraph.rightToLeft ? last.x + last.width : end) + spaces
  }
  const inside = sumOf({ laid, line }, holder.from, at)
  return holder.level % 2 === 1 ? holder.x + holder.width - inside : holder.x + inside
}
function sumOf({ laid, line }: Pick<PlacedLine, 'laid' | 'line'>, from: number, to: number): number {
  let sum = 0
  for (let i = from; i < to; i++) sum += advanceAt(laid.shaped, line, i)
  return sum
}
export function placeAt(layout: TextLayout, x: number, y: number): TextPlace {
  const column = layout.lines.reduce((best, l) => (x >= l.left - 0.01 && l.column > best ? l.column : best), 0),
    lines = layout.lines.filter((l) => l.column === column)
  const localY = y - (layout.baseline?.(x) ?? 0)
  const line = lines.find((l) => localY < l.top + l.line.height) ?? lines.at(-1)
  return line === undefined
    ? { paragraph: 0, at: 0 }
    : { paragraph: line.paragraph, at: characterIn(line, x - line.left) }
}
function characterIn({ laid, line }: PlacedLine, x: number): number {
  const items = placeItems(laid, line),
    { text, widths } = laid.shaped
  const first = items[0],
    item = items.find((i) => x < i.x + i.width) ?? items.at(-1)
  if (first === undefined || item === undefined) return line.from
  const back = item.level % 2 === 1
  let at = back ? item.x + item.width : item.x
  for (let i = item.from; i < item.to;) {
    const width = advanceAt(laid.shaped, line, i),
      middle = back ? at - width / 2 : at + width / 2
    let next = i + 1
    while (next < item.to && (widths[next] ?? 0) === 0 && text.charCodeAt(next) !== 9) next++
    if (back ? x > middle : x < middle) return i
    at += back ? -width : width
    i = next
  }
  return item.to
}
export function selectionFrames(layout: TextLayout, from: TextPlace, to: TextPlace): readonly Frame[] {
  const [a, b] =
    from.paragraph < to.paragraph || (from.paragraph === to.paragraph && from.at <= to.at) ? [from, to] : [to, from]
  const out: Frame[] = []
  for (const placed of layout.lines) {
    const { paragraph, line, laid, left, top } = placed
    if (paragraph < a.paragraph || paragraph > b.paragraph) continue
    const start = paragraph === a.paragraph ? Math.max(line.from, a.at) : line.from,
      end = paragraph === b.paragraph ? Math.min(line.to, b.at) : line.to
    if (start > end || (start === end && !(line.from === line.to))) continue
    for (const item of placeItems(laid, line)) {
      const first = Math.max(start, item.from),
        last = Math.min(end, item.to)
      if (first >= last) continue
      const lead = sumOf(placed, item.from, first),
        width = sumOf(placed, first, last)
      out.push({
        x: left + (item.level % 2 === 1 ? item.x + item.width - lead - width : item.x + lead),
        y: top,
        width,
        height: line.height,
      })
    }
    if (line.ended && end === line.to && paragraph < b.paragraph)
      out.push({ x: left + line.x + line.width, y: top, width: line.height * 0.3, height: line.height })
  }
  const { baseline } = layout
  if (!baseline) return out
  return out.flatMap((frame) => {
    const count = Math.min(512, Math.max(1, Math.ceil(frame.width / 2))),
      width = frame.width / count
    return Array.from({ length: count }, (_, i) => {
      const x = frame.x + width * i
      return { x, y: frame.y + baseline(x + width / 2), width, height: frame.height }
    })
  })
}
