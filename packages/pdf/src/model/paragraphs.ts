import type { Area } from './page-content.ts'

export type Align = 'left' | 'center' | 'right'
interface Row {
  readonly text: string
  readonly box: Area
  readonly font: string
  readonly size: number
  readonly color: string
  readonly angle: number
}
interface Based extends Row {
  readonly base: { readonly x: number; readonly y: number }
}

const narrow = 25
const isItem = /^(?:[•◦▪‣*–—-]|\(?(?:\d{1,3}|[a-z])[.)])\s/iu

export function around(boxes: readonly Area[]): Area {
  const x = Math.min(...boxes.map((box) => box.x))
  const y = Math.min(...boxes.map((box) => box.y))
  const right = Math.max(...boxes.map((box) => box.x + box.width))
  const bottom = Math.max(...boxes.map((box) => box.y + box.height))
  return { x, y, width: right - x, height: bottom - y }
}

const spread = (values: readonly number[]): number => Math.max(...values) - Math.min(...values)

export function alignOf(rows: readonly Row[]): Align | undefined {
  const [first, ...rest] = rows
  if (first === undefined || rest.length === 0) return 'left'
  const near = first.size * 0.6
  const lefts = rest.map(({ box }) => box.x)
  const isIndent = first.box.x - Math.min(...lefts) > -near && first.box.x - Math.min(...lefts) < first.size * 4
  if (spread(lefts) < near && isIndent) return 'left'
  if (spread(rows.map(({ box }) => box.x + box.width / 2)) < near) return 'center'
  return spread(rows.map(({ box }) => box.x + box.width)) < near ? 'right' : undefined
}

function hasNeighbour(row: Based, rows: readonly Based[], within: number): boolean {
  return rows.some(({ base, box }) => {
    const gap = Math.max(box.x - row.box.x - row.box.width, row.box.x - box.x - box.width)
    return base !== row.base && Math.abs(base.y - row.base.y) < row.size * 0.2 && gap < within
  })
}

function isFull(row: Based, next: Based, across: number): boolean {
  const word = next.text.split(/\s/u)[0]?.length ?? 0
  const letter = row.box.width / Math.max(1, row.text.length)
  return row.box.width + (word + 1) * letter > across - letter
}

function follows(group: readonly Based[], next: Based): boolean {
  const last = group.at(-1)
  if (last === undefined || last.angle !== 0 || next.angle !== 0) return false
  const down = next.base.y - last.base.y
  const before = group.at(-2)
  const isSpaced = before !== undefined && Math.abs(down - (last.base.y - before.base.y)) > last.size * 0.15
  const isAlike = last.font === next.font && last.color === next.color && Math.abs(last.size - next.size) < 0.1
  if (!isAlike || isSpaced || down < last.size * 0.8 || down > last.size * 2 || isItem.test(next.text)) return false
  return alignOf([...group, next]) !== undefined
}

export function paragraphsOf<Line extends Based>(rows: readonly Line[]): readonly (readonly Line[])[] {
  const candidates: Line[][] = []
  for (const row of rows) {
    const group = candidates.at(-1)
    const isAlone = hasNeighbour(row, rows, row.size * 1.5)
    if (group !== undefined && !isAlone && follows(group, row)) group.push(row)
    else candidates.push([row])
  }
  return candidates.flatMap((group) => {
    const across = Math.max(...group.map(({ box }) => box.width))
    const isNarrow = Math.max(...group.map(({ text }) => text.length)) < narrow
    const parts: Line[][] = []
    for (const row of group) {
      const last = parts.at(-1)?.at(-1)
      const isJoined = last !== undefined && isFull(last, row, across) && (!isNarrow || /^\p{Ll}/u.test(row.text))
      if (isJoined) parts.at(-1)?.push(row)
      else parts.push([row])
    }
    return parts
  })
}

export function textOf(rows: readonly { readonly text: string }[]): string {
  return rows.map(({ text }) => text).reduce((all, text) => all + (/\p{L}-$/u.test(all) ? '' : ' ') + text)
}
