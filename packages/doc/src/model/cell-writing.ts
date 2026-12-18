import { isRefusal, refuse, some } from '@office/core'
import { child, element, elementsOf, type Element } from '@office/ooxml'
import { cellSettings, inLines, paragraphSettings, runsFor } from './content-blocks.ts'
import type { CellInput, CellLook } from './content-input.ts'
import { paragraphsIn } from './flow.ts'
import { insertAt, joinedRuns } from './inline-tree.ts'
import type { Making } from './making.ts'
import { withTextStyle } from './style-input.ts'
import { mapCells, mapRows, withContent, type Area } from './table-changes.ts'
import { seatsOf } from './table-grid.ts'
import type { Invalid } from './targets.ts'
import { cleanText, lookAt, replacedText, restyled, restyledMark } from './text-changes.ts'
import { rewritten } from './text-steps.ts'
import { idOf, withId, withProperties } from './tree.ts'

function withWords(making: Making, cell: Element, words: Exclude<CellInput, string>['text']): Element | Invalid {
  if (words === undefined) return cell
  const there = some([...paragraphsIn(elementsOf(cell))])
  if (there === undefined || elementsOf(cell).some((c) => c.name === 'w:tbl')) return refuse('invalid', 'That cell holds a table. Change the text of a paragraph in it')
  const length = there.reduce((sum, p) => sum + making.doc.inline(p).text.length + 1, -1), lines = inLines(words)
  if (typeof words === 'string') return withContent(cell, rewritten(making.doc, there, { from: 0, to: length }, cleanText(words), making.block))
  const [first] = there, look = lookAt(first, 0, true), emptied = replacedText(first, 0, making.doc.inline(first).text.length, ''), out: Element[] = []
  for (const [i, line] of lines.entries()) {
    const id = i === 0 ? idOf(first) ?? making.block() : making.block(), runs = runsFor(making, line, look, id)
    if (isRefusal(runs)) return runs
    out.push(withId(joinedRuns(insertAt(emptied, 0, runs)), id))
  }
  return withContent(cell, out)
}
export function writtenCell(making: Making, cell: Element, input: CellInput): Element | Invalid {
  const look = typeof input === 'string' ? { text: input } : input, worded = withWords(making, cell, look.text)
  return isRefusal(worded) ? worded : lookedCell(making, worded, look)
}
export function lookedCell(making: Making, cell: Element, look: CellLook): Element | Invalid {
  const inside: Element[] = [], { style } = look, styled = style === undefined ? undefined : (e: Element): Element => withTextStyle(e, style, making.theme)
  for (const c of elementsOf(cell)) {
    if (c.name !== 'w:p') { if (c.name !== 'w:tcPr') inside.push(c); continue }
    const settings = paragraphSettings(making, child(c, 'w:pPr') ?? element('w:pPr'), look.named, look.paragraph)
    if (isRefusal(settings)) return settings
    const p = withProperties(c, 'w:pPr', () => settings)
    inside.push(styled === undefined ? p : restyledMark(restyled(p, 0, making.doc.inline(p).text.length, styled), styled))
  }
  return withProperties(withContent(cell, inside), 'w:tcPr', (p) => cellSettings(making, p, look))
}
export function writtenInto(making: Making, table: Element, area: Area, content: readonly (readonly CellInput[])[] | undefined, look: CellLook | undefined): Element | Invalid {
  const rows = area.bottom - area.top + 1, columns = area.right - area.left + 1, widest = (content ?? []).reduce((most, r) => Math.max(most, r.length), 0)
  if ((content?.length ?? 0) > rows || widest > columns) return refuse('invalid', `The content has ${content?.length ?? 0} rows and ${widest} columns, and those cells have ${rows} rows and ${columns} columns`)
  const wrong: Invalid[] = []
  const next = mapRows(table, (row, r) => {
    if (r < area.top || r > area.bottom) return [row]
    const seats = seatsOf(row, r)
    return [mapCells(row, (cell, i) => {
      const s = seats[i], input = s === undefined ? undefined : content?.[r - area.top]?.[s.column - area.left], inside = s !== undefined && s.column + s.wide > area.left && s.column <= area.right
      if (s === undefined || !inside) return [cell]
      if (s.merge === 'goes-on' && input !== undefined && input !== '') wrong.push(refuse('invalid', 'One of those cells is covered by a merged cell. Write into its first cell'))
      const worded = input === undefined || s.merge === 'goes-on' || s.column < area.left ? cell : writtenCell(making, cell, input), done = isRefusal(worded) || look === undefined ? worded : lookedCell(making, worded, look)
      if (isRefusal(done)) { wrong.push(done); return [cell] }
      return [done]
    })]
  })
  return wrong[0] ?? next
}
