import { everyElement, mapElements, textOf, withChildren, type Element, type Node } from '@office/ooxml'
import { tagOf } from './inline.ts'
import { cleanText, textNodes } from './text-changes.ts'

const leaves: ReadonlySet<string> = new Set(['w:tab', 'w:br', 'w:cr', 'w:drawing', 'w:pict', 'w:object', 'w:sym'])
interface Words {
  readonly node: Element
  readonly from: number
  readonly text: string
}
interface Control {
  readonly node: Element
  readonly from: number
}
interface Written {
  readonly text: string
  readonly words: readonly Words[]
  readonly controls: readonly Control[]
}
export interface Seat {
  readonly from: number
  readonly to: number
  readonly value: string
}
export const isSlotControl = (e: Element): boolean => e.name === 'w:sdt' && tagOf(e)?.startsWith('ao-slot:') === true
export function writtenIn(paragraph: Element): Written {
  const words: Words[] = [],
    controls: Control[] = []
  let text = ''
  const walk = (e: Element): void => {
    for (const c of e.children) {
      if (typeof c === 'string' || c.name === 'w:p') continue
      if (c.name === 'w:t') {
        const said = textOf(c)
        words.push({ node: c, from: text.length, text: said })
        text += said
      } else if (isSlotControl(c)) {
        controls.push({ node: c, from: text.length })
        text += '\uFFFC'
      } else {
        if (leaves.has(c.name)) text += '\uFFFC'
        walk(c)
      }
    }
  }
  walk(paragraph)
  return { text, words, controls }
}
const found = (text: string) => [...text.matchAll(/\{\{([A-Za-z][A-Za-z0-9_]{0,39})\}\}/g)]
export const keysIn = (blocks: readonly Element[]): readonly string[] => [
  ...new Set(
    blocks
      .flatMap((b) => [...everyElement(b)])
      .filter((e) => e.name === 'w:p')
      .flatMap((p) => found(writtenIn(p).text).flatMap(([, key]) => key ?? [])),
  ),
]
export function replacedWords(paragraph: Element, { text, words }: Written, seats: readonly Seat[]): Element {
  if (seats.length === 0) return paragraph
  const next = new Map<Element, readonly Element[]>()
  for (const { node, from, text: said } of words) {
    const to = from + said.length,
      inside = seats.filter((f) => f.from < to && f.to > from)
    if (inside.length === 0) continue
    let at = from,
      made = ''
    for (const f of inside) {
      made += text.slice(at, Math.max(at, f.from)) + (f.from >= from ? f.value : '')
      at = Math.min(to, f.to)
    }
    next.set(node, textNodes(made + text.slice(at, to)))
  }
  const put = (e: Element): Element =>
    withChildren(
      e,
      e.children.flatMap((c): readonly Node[] =>
        typeof c === 'string' ? [c] : c.name === 'w:p' ? [c] : (next.get(c) ?? [put(c)]),
      ),
    )
  return put(paragraph)
}
function filled(paragraph: Element, values: ReadonlyMap<string, string>): Element {
  const written = writtenIn(paragraph)
  return replacedWords(
    paragraph,
    written,
    found(written.text).flatMap(({ 0: said, 1: key = '', index }) => {
      const value = values.get(key)
      return value === undefined ? [] : [{ from: index, to: index + said.length, value }]
    }),
  )
}
export const asWritten = (value: string): string => cleanText(value).replaceAll('\n', '\v')
export function withValues(blocks: readonly Element[], given: Readonly<Record<string, string>>): readonly Element[] {
  const values = new Map(Object.entries(given).map(([key, value]) => [key, asWritten(value)] as const))
  return blocks.map((b) => mapElements(b, (e) => (e.name === 'w:p' ? filled(e, values) : e)))
}
