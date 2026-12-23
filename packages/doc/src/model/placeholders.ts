import { everyElement, mapElements, textOf, withChildren, type Element, type Node } from '@office/ooxml'
import { cleanText, textNodes } from './text-changes.ts'

const leaves: ReadonlySet<string> = new Set(['w:tab', 'w:br', 'w:cr', 'w:drawing', 'w:pict', 'w:object', 'w:sym'])
interface Words {
  readonly node: Element
  readonly from: number
  readonly text: string
}
const found = (text: string) => [...text.matchAll(/\{\{([A-Za-z][A-Za-z0-9_]{0,39})\}\}/g)]
interface Written {
  readonly text: string
  readonly words: readonly Words[]
}
function writtenIn(paragraph: Element): Written {
  const words: Words[] = []
  let text = ''
  const walk = (e: Element): void => {
    for (const c of e.children) {
      if (typeof c === 'string' || c.name === 'w:p') continue
      if (c.name === 'w:t') {
        const said = textOf(c)
        words.push({ node: c, from: text.length, text: said })
        text += said
      } else {
        if (leaves.has(c.name)) text += '\uFFFC'
        walk(c)
      }
    }
  }
  walk(paragraph)
  return { text, words }
}
export const keysIn = (blocks: readonly Element[]): readonly string[] => [
  ...new Set(
    blocks
      .flatMap((b) => [...everyElement(b)])
      .filter((e) => e.name === 'w:p')
      .flatMap((p) => found(writtenIn(p).text).flatMap(([, key]) => key ?? [])),
  ),
]
function filled(paragraph: Element, values: ReadonlyMap<string, string>): Element {
  const { text, words } = writtenIn(paragraph),
    seats = found(text).flatMap(({ 0: said, 1: key = '', index }) => {
      const value = values.get(key)
      return value === undefined ? [] : [{ from: index, to: index + said.length, value }]
    })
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
export function withValues(blocks: readonly Element[], given: Readonly<Record<string, string>>): readonly Element[] {
  const values = new Map(
    Object.entries(given).map(([key, value]) => [key, cleanText(value).replaceAll('\n', '\v')] as const),
  )
  return blocks.map((b) => mapElements(b, (e) => (e.name === 'w:p' ? filled(e, values) : e)))
}
