import { mapElements, numberAt, textOf, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import { columnKey, rowKey } from '../model/ids.ts'
import { areasIn, refOf, type View } from './places.ts'

const holders: ReadonlySet<string> = new Set(['ref', 'sqref', 'topLeftCell', 'activeCell', 'r'])
const needs: ReadonlySet<string> = new Set(['ignoredError', 'protectedRange', 'cellWatch', 'sortCondition', 'sortState', 'inputCells', 'xm:sqref'])
const gone = 'gone'
export function movedRefs(e: Element, view: View): Element | undefined {
  const { sheet } = view, moved = (text: string): string => areasIn(text).flatMap((a) => refOf(sheet, a) ?? []).join(' ')
  const breaks = (holder: Element): Element => withChildren(holder, holder.children.flatMap((b): readonly Node[] => {
    if (typeof b === 'string') return [b]
    const id = numberAt(b, 'id') ?? 0, at = holder.name === 'rowBreaks' ? sheet.rows.positionOf(rowKey(id)) : sheet.columns.positionOf(columnKey(id))
    return at === undefined ? [] : [withAttributes(b, { id: at })]
  }))
  const next = mapElements(e, (x) => {
    if (x.name === 'rowBreaks' || x.name === 'colBreaks') return breaks(x)
    if (x.name === 'xm:sqref') { const text = moved(textOf(x)); return text === '' ? { ...x, name: gone } : withChildren(x, [text]) }
    const held = Object.entries(x.attributes).filter(([name]) => holders.has(name))
    if (held.length === 0) return x
    const changed = held.map(([name, value]): readonly [string, string | undefined] => { const text = moved(value); return [name, text === '' ? undefined : text] })
    return needs.has(x.name) && changed.some(([, v]) => v === undefined) ? { ...x, name: gone } : withAttributes(x, Object.fromEntries(changed))
  })
  return emptied(next)
}
function emptied(e: Element): Element | undefined {
  if (e.name === gone) return undefined
  const inside = e.children.flatMap((c): readonly Node[] => { const kept = typeof c === 'string' ? c : emptied(c); return kept === undefined ? [] : [kept] })
  const item = lists.get(e.name)
  return item !== undefined && !inside.some((c) => typeof c !== 'string' && c.name === item) ? undefined : withChildren(e, inside)
}
const lists: ReadonlyMap<string, string> = new Map([['ignoredErrors', 'ignoredError'], ['protectedRanges', 'protectedRange'], ['cellWatches', 'cellWatch']])
