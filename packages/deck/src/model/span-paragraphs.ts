import { bytesOfText, child, element, elementsOf, withChild, withChildren, without, type Element } from '@office/ooxml'
import { contentMark } from './encoding.ts'
import { marksIn } from './link-fields.ts'
import { order } from './order.data.ts'
import { acrossOf, bareCell, downOf, isCovered } from './table-cells.ts'
import { rowIds, columnIds } from './table-ids.ts'
import { bodyText, paragraphsOf } from './text-body.ts'

const uri = 'urn:agent-office:merged-paragraphs:1'
const bodyOf = (cell: Element) => child(cell, 'a:txBody')
const mark = (body: Element) => contentMark(bytesOfText(bodyText(body)))
function slotMark(table: Element) {
  const rows = rowIds(table),
    columns = columnIds(table)
  return (y: number, x: number, across: number, down: number) =>
    contentMark(bytesOfText(JSON.stringify([rows.slice(y, y + down), columns.slice(x, x + across)])))
}
function reset(cell: Element) {
  const extensions = child(cell, 'a:extLst')
  if (!extensions) return cell
  const keep = elementsOf(extensions).filter((item) => item.attributes['uri'] !== uri)
  if (keep.length === elementsOf(extensions).length) return cell
  return keep.length === 0 ? without(cell, 'a:extLst') : withChild(cell, withChildren(extensions, keep), order.cell)
}
function withParagraphs(cell: Element, paragraphs: readonly Element[]) {
  const body = bodyOf(cell)
  if (!body) return cell
  const other = elementsOf(body).filter((e) => e.name !== 'a:p')
  return withChild(cell, withChildren(body, [...other, ...paragraphs]), order.cell)
}
export function emptied(cell: Element) {
  const blank = bodyOf(bareCell(cell))
  return blank ? withChild(reset(cell), blank, order.cell) : reset(cell)
}
export function joinedCell(
  table: Element,
  first: Element,
  cells: readonly Element[],
  top: number,
  left: number,
  across: number,
) {
  const portions = cells.map((cell) => {
    if (isCovered(cell)) return []
    const paragraphs = paragraphsOf(bodyOf(cell))
    return paragraphs.some((p) => elementsOf(p).some((c) => c.name === 'a:r' || c.name === 'a:fld')) ? paragraphs : []
  })
  const combined = portions.flat()
  const owner = reset(first)
  if (combined.length === 0) return owner
  const joined = withParagraphs(owner, combined)
  const body = bodyOf(joined)
  if (!body || marksIn(body).length > 0 || cells.some(isCovered) || portions.slice(1).every((p) => p.length === 0))
    return joined
  const grouping = element('ao:paragraphs', {
    'xmlns:ao': uri,
    slots: slotMark(table)(top, left, across, cells.length / across),
    counts: portions.map((p) => p.length).join(','),
    mark: mark(body),
  })
  const extension = element('a:ext', { uri }, [grouping])
  const list = child(joined, 'a:extLst') ?? element('a:extLst')
  return withChild(joined, withChildren(list, [...list.children, extension]), order.cell)
}
function separate(cells: readonly Element[], matches: (owner: Element) => string) {
  const owner = cells[0]
  if (!owner) return cells
  const extensions = child(owner, 'a:extLst')
  const source = extensions ? elementsOf(extensions).find((item) => item.attributes['uri'] === uri) : undefined
  if (!source) return cells
  const cleared = cells.map(reset)
  const saved = child(source, 'ao:paragraphs')
  const body = bodyOf(owner)
  if (
    !body ||
    !saved ||
    saved.attributes['slots'] !== matches(owner) ||
    acrossOf(owner) * downOf(owner) !== cells.length ||
    saved.attributes['mark'] !== mark(body) ||
    marksIn(body).length > 0
  )
    return cleared
  const paragraphs = paragraphsOf(body)
  const counts = (saved.attributes['counts'] ?? '').split(',').map(Number)
  if (
    counts.length !== cells.length ||
    counts.some((count) => !Number.isSafeInteger(count) || count < 0) ||
    counts.reduce((sum, n) => sum + n, 0) !== paragraphs.length
  )
    return cleared
  if (cells.slice(1).some((cell) => !bodyOf(cell) || bodyText(bodyOf(cell)) !== '')) return cleared
  let offset = 0
  return cleared.map((cell, i) => {
    const length = counts[i] ?? 0
    const section = paragraphs.slice(offset, offset + length)
    offset += length
    return section.length === 0 ? emptied(cell) : withParagraphs(cell, section)
  })
}
interface GridCell {
  readonly cell: Element
  readonly owner: string
}
export function unjoined(table: Element, lines: readonly (readonly GridCell[])[], owners: ReadonlySet<string>) {
  const stamp = slotMark(table)
  const groups = new Map<string, Element[]>()
  for (const line of lines)
    for (const entry of line)
      if (owners.has(entry.owner)) {
        const group = groups.get(entry.owner)
        if (group) group.push(entry.cell)
        else groups.set(entry.owner, [entry.cell])
      }
  const values = new Map<string, Iterator<Element>>()
  return lines.map((line, y) =>
    line.map((entry, x) => {
      const cells = groups.get(entry.owner)
      if (!cells) return entry
      let group = values.get(entry.owner)
      if (!group) {
        group = separate(cells, (owner) => stamp(y, x, acrossOf(owner), downOf(owner))).values()
        values.set(entry.owner, group)
      }
      const next = group.next()
      return next.done ? entry : { cell: next.value, owner: 'apart' + y + '/' + x }
    }),
  )
}
