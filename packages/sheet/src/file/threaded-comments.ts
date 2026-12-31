import { Schema } from 'effect'
import { attribute, child, childrenOf, element, flagAt, textOf, writeXml, type Element } from '@office/ooxml'
import { Comment } from '@office/draw'
import { columnName, columnNamed, rowName, rowNamed, columnKey, rowKey, type SheetId } from '../model/ids.ts'
import { columnLetters } from '../model/address.ts'
import { idFor } from './format-rules.ts'
import { areaIn, type View } from './places.ts'
const readComment = Schema.decodeUnknownSync(Comment)

const hexOf = (guid: string | undefined): string => (guid ?? '').replace(/[^0-9A-Fa-f]/g, '').toUpperCase()
export const guidFor = (id: string): string => {
  const hex = id.slice(2)
  return /^[0-9A-F]{32}$/.test(hex)
    ? `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`
    : idFor(id)
}
export const cellAnchor = (sheet: SheetId, row: number, column: number): string => {
  const r = rowName(rowKey(row)),
    c = columnName(columnKey(column))
  return `${sheet}/${r}:${r}/${c}:${c}`
}

export const peopleIn = (tree: Element | undefined): ReadonlyMap<string, string> =>
  new Map(
    childrenOf(tree, 'person').map((p): readonly [string, string] => [
      attribute(p, 'id') ?? '',
      attribute(p, 'displayName') ?? '',
    ]),
  )
export function readThreads(tree: Element, sheet: SheetId, people: ReadonlyMap<string, string>): readonly Comment[] {
  const all = childrenOf(tree, 'threadedComment'),
    replies = Map.groupBy(
      all.filter((c) => attribute(c, 'parentId') !== undefined),
      (c) => attribute(c, 'parentId') ?? '',
    )
  const said = (c: Element): Readonly<Record<string, unknown>> => {
    const by = attribute(c, 'personId') ?? '',
      when = attribute(c, 'dT') ?? ''
    return {
      id: `m_${hexOf(attribute(c, 'id'))}`,
      by: `u_${hexOf(by) === '' ? '0' : hexOf(by)}`,
      byName: people.get(by) ?? '',
      when: momentOf(when),
      text: textOf(child(c, 'text')),
    }
  }
  return all
    .filter((c) => attribute(c, 'parentId') === undefined)
    .flatMap((c) => {
      const area = areaIn(attribute(c, 'ref'))
      return area === undefined
        ? []
        : [
            readComment({
              ...said(c),
              at: cellAnchor(sheet, area.fromRow, area.fromColumn),
              open: !(flagAt(c, 'done') ?? false),
              replies: (replies.get(attribute(c, 'id') ?? '') ?? []).map(said),
            }),
          ]
    })
}

export interface Said {
  readonly id: string
  readonly by: string
  readonly byName: string
  readonly when: string
  readonly text: string
}
export interface Thread {
  readonly row: number
  readonly column: number
  readonly was: string
  readonly open: boolean
  readonly said: readonly Said[]
}
export function threadsOn({ book, sheet }: View): readonly Thread[] {
  const found = new Map<string, Thread>()
  for (const c of book.margin.comments) {
    const [on, rows, columns] = c.at.split('/')
    if (on !== sheet.id) continue
    const r = rows === undefined ? rowKey(1) : rowNamed(rows.split(':')[0] ?? ''),
      k = columns === undefined ? columnKey(1) : columnNamed(columns.split(':')[0] ?? '')
    const row = r === undefined ? undefined : sheet.rows.positionOf(r),
      column = k === undefined ? undefined : sheet.columns.positionOf(k)
    if (row === undefined || column === undefined) continue
    const key = `${row}:${column}`,
      before = found.get(key),
      said = [c, ...c.replies].map(({ id, by, byName, when, text }) => ({ id, by, byName, when, text }))
    found.set(
      key,
      before === undefined
        ? { row, column, was: `${columnLetters(k ?? 1)}${r ?? 1}`, open: c.open, said }
        : { ...before, open: before.open || c.open, said: [...before.said, ...said] },
    )
  }
  return [...found.values()]
}
export const threadRef = (t: { readonly row: number; readonly column: number }): string =>
  `${columnLetters(t.column)}${t.row}`
function momentOf(when: string): string {
  const m = /^(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d)(?:\.(\d{1,3})\d*)?Z?$/.exec(when)
  return m === null ? when : `${m[1] ?? ''}.${(m[2] ?? '').padEnd(3, '0')}Z`
}
const moment = (when: string): string | undefined => {
  const m = /^(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d)(\.\d{1,2})?/.exec(when)
  return m === null ? undefined : `${m[1] ?? ''}${m[2] ?? '.00'}`
}
const xmlns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
export function writeThreads(threads: readonly Thread[], old: Element | undefined): string {
  const was = new Map(
    childrenOf(old, 'threadedComment').map((c): readonly [string, Element] => [hexOf(attribute(c, 'id')), c]),
  )
  const all = threads.flatMap((t) =>
    t.said.map((s, i) => {
      const id = guidFor(s.id),
        root = t.said[0],
        before = was.get(hexOf(id)),
        same = before !== undefined && textOf(child(before, 'text')) === s.text
      const extra = same ? before.children.filter((c) => typeof c !== 'string' && c.name !== 'text') : []
      return element(
        'threadedComment',
        {
          ref: threadRef(t),
          dT: moment(s.when),
          personId: guidFor(s.by),
          id,
          parentId: i === 0 || root === undefined ? undefined : guidFor(root.id),
          done: i === 0 && !t.open ? true : undefined,
        },
        [element('text', {}, [s.text]), ...extra],
      )
    }),
  )
  return writeXml(element('ThreadedComments', { xmlns }, all))
}
export function writePeople(old: Element | undefined, needed: ReadonlyMap<string, string>): string | undefined {
  const known = new Set(childrenOf(old, 'person').map((p) => hexOf(attribute(p, 'id')))),
    added = [...needed].filter(([id]) => !known.has(hexOf(guidFor(id))))
  if (added.length === 0) return undefined
  const people = added.map(([id, name]) =>
    element('person', {
      displayName: name === '' ? 'Unknown' : name,
      id: guidFor(id),
      userId: guidFor(id),
      providerId: 'None',
    }),
  )
  return writeXml({ ...(old ?? element('personList', { xmlns })), children: [...(old?.children ?? []), ...people] })
}
export const threadsMeaning = (view: View): unknown => threadsOn(view)
