import { Schema } from 'effect'
import {
  attribute,
  child,
  childrenOf,
  element,
  elementsOf,
  readXml,
  BrokenXml,
  textOf,
  withAttributes,
  writeXml,
  type Element,
} from '@office/ooxml'
import { refuse, type Refusal } from '@office/core'
import { columnLetters } from '../model/address.ts'
import { Note } from '../model/sheet-parts.ts'
import type { Theme } from '../model/workbook.ts'
import { writeEscaped } from './escaped-text.ts'
import { areaIn, type View } from './places.ts'
import { readText, writtenText } from './rich-text.ts'
import { guidFor, threadRef, type Thread } from './threaded-comments.ts'

export const ourName = 'Agent Office'
const explained =
  'Your version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924'
const fallbackHeader = `[Threaded comment]\n\n${explained}\n\nComment:\n    `
const threadAuthor = /^tc=\{[A-Fa-f0-9]{8}-[A-Fa-f0-9]{4}-[A-Fa-f0-9]{4}-[A-Fa-f0-9]{4}-[A-Fa-f0-9]{12}\}$/
const authorsIn = (tree: Element | undefined): readonly string[] =>
  childrenOf(child(tree, 'authors'), 'author').map(textOf)
export function readNotes(tree: Element, theme: Theme, threads: Element | undefined): readonly Note[] {
  const authors = authorsIn(tree)
  const placeholders = new Set<string>()
  for (const thread of childrenOf(threads, 'threadedComment')) {
    const id = attribute(thread, 'id'),
      cell = attribute(thread, 'ref')
    if (cell !== undefined && id !== undefined && attribute(thread, 'parentId') === undefined)
      placeholders.add(cell.toUpperCase() + ':tc=' + id.toUpperCase())
  }
  return childrenOf(child(tree, 'commentList'), 'comment').flatMap((c) => {
    const by = authors[Number(attribute(c, 'authorId') ?? 0)] ?? '',
      cell = attribute(c, 'ref') ?? '',
      area = areaIn(cell),
      said = child(c, 'text')
    if (
      area === undefined ||
      (by.startsWith('tc=') && placeholders.has(cell.toUpperCase() + ':tc=' + by.slice(3).toUpperCase()))
    )
      return []
    const text = said === undefined ? '' : readText(said, theme).text
    if (threadAuthor.test(by) && text.startsWith(fallbackHeader)) return []
    return [
      Schema.decodeUnknownSync(Note)({
        row: area.fromRow,
        column: area.fromColumn,
        text,
        by,
        ...(by === ourName ? { ours: true } : {}),
      }),
    ]
  })
}

export interface PlacedNote {
  readonly row: number
  readonly column: number
  readonly text: string
  readonly by: string
  readonly was: string | undefined
}
export function notesOn({ sheet }: View): readonly PlacedNote[] {
  const found = new Map<string, PlacedNote>()
  for (const n of sheet.parts.notes) {
    const row = sheet.rows.positionOf(n.row),
      column = sheet.columns.positionOf(n.column)
    if (row === undefined || column === undefined) continue
    const key = `${row}:${column}`,
      before = found.get(key)
    found.set(
      key,
      before === undefined
        ? { row, column, text: n.text, by: n.by, was: `${columnLetters(n.column)}${n.row}` }
        : { ...before, text: `${before.text}\n${n.text}`, was: undefined },
    )
  }
  return [...found.values()]
}
const threadText = (t: Thread): string => fallbackHeader + t.said.map(({ text }) => text).join('\nReply:\n    ')
const font = (): Element =>
  element('rPr', {}, [
    element('sz', { val: 9 }),
    element('color', { indexed: 81 }),
    element('rFont', { val: 'Tahoma' }),
    element('family', { val: 2 }),
  ])

export function writeNotes(
  notes: readonly PlacedNote[],
  threads: readonly Thread[],
  old: Element | undefined,
  theme: Theme,
): string {
  const before = childrenOf(child(old, 'commentList'), 'comment'),
    byPlace = new Map(before.map((c): readonly [string, Element] => [attribute(c, 'ref') ?? '', c])),
    authors = [...authorsIn(old)]
  const authorId = (name: string): number => {
    const known = authors.indexOf(name)
    return known >= 0 ? known : authors.push(name) - 1
  }
  const list = [
    ...notes.map((n) => {
      const same = n.was === undefined ? undefined : byPlace.get(n.was),
        said = child(same, 'text')
      if (
        same !== undefined &&
        said !== undefined &&
        authors[Number(attribute(same, 'authorId') ?? 0)] === n.by &&
        readText(said, theme).text === n.text
      )
        return withAttributes(same, { ref: threadRef(n) })
      return element('comment', { ref: threadRef(n), authorId: authorId(n.by), shapeId: 0 }, [
        element('text', {}, [element('r', {}, [font(), writtenText(n.text)])]),
      ])
    }),
    ...threads.map((t) => {
      const root = guidFor(t.said[0]?.id ?? ''),
        same = before.find((c) => attribute(c, 'xr:uid') === root)
      return {
        ...withAttributes(same ?? element('comment'), {
          ref: threadRef(t),
          authorId: authorId(`tc=${root}`),
          shapeId: 0,
        }),
        children: [element('text', {}, [element('t', { 'xml:space': 'preserve' }, [writeEscaped(threadText(t))])])],
      }
    }),
  ]
  const order = (c: Element): number => {
    const area = areaIn(attribute(c, 'ref'))
    return area === undefined ? 0 : area.fromRow * 20_000 + area.fromColumn
  }
  const root = withAttributes(
    old ?? element('comments', { xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main' }),
    {},
  )
  return writeXml({
    ...root,
    children: [
      element(
        'authors',
        {},
        authors.map((a) => element('author', {}, [a])),
      ),
      element(
        'commentList',
        {},
        list.sort((a, b) => order(a) - order(b)),
      ),
      ...elementsOf(root).filter((c) => c.name === 'extLst'),
    ],
  })
}

export interface ShapePlace {
  readonly row: number
  readonly column: number
  readonly was: string | undefined
}
const shown = (parent: Element | undefined, name: string): number => Number(textOf(child(parent, name)).trim())
const dataOf = (shape: Element): Element | undefined => {
  const data = child(shape, 'x:ClientData')
  return attribute(data, 'ObjectType') === 'Note' ? data : undefined
}
export function readShapes(text: string): Element | Refusal<'invalid'> {
  try {
    return readXml(text)
  } catch (problem) {
    if (problem instanceof BrokenXml) return refuse('invalid', problem.message)
    throw problem
  }
}
export const holdsControls = (tree: Element): boolean =>
  elementsOf(tree).some(
    (e) => e.name === 'v:shape' && child(e, 'x:ClientData') !== undefined && dataOf(e) === undefined,
  )
const anchorText = (row: number, column: number): string =>
  [column, 15, Math.max(0, row - 2), 10, column + 2, 31, row + 3, 9].join(', ')
function movedShape(shape: Element, at: ShapePlace): Element {
  const data = dataOf(shape),
    by = { rows: at.row - 1 - shown(data, 'x:Row'), columns: at.column - 1 - shown(data, 'x:Column') }
  if (data === undefined || (by.rows === 0 && by.columns === 0)) return shape
  const next = data.children.map((c) => {
    if (typeof c === 'string') return c
    if (c.name === 'x:Row') return element('x:Row', {}, [String(at.row - 1)])
    if (c.name === 'x:Column') return element('x:Column', {}, [String(at.column - 1)])
    if (c.name !== 'x:Anchor') return c
    const n = textOf(c)
      .split(',')
      .map((v) => Number(v.trim()))
    return element('x:Anchor', {}, [
      n
        .map((v, i) => (i % 4 === 0 ? Math.max(0, v + by.columns) : i % 4 === 2 ? Math.max(0, v + by.rows) : v))
        .join(', '),
    ])
  })
  return { ...shape, children: shape.children.map((c) => (c === data ? { ...data, children: next } : c)) }
}
export function writeShapes(places: readonly ShapePlace[], old: Element | undefined, sheetNumber: number): string {
  const base =
    old ??
    element(
      'xml',
      {
        'xmlns:v': 'urn:schemas-microsoft-com:vml',
        'xmlns:o': 'urn:schemas-microsoft-com:office:office',
        'xmlns:x': 'urn:schemas-microsoft-com:office:excel',
      },
      [element('o:shapelayout', { 'v:ext': 'edit' }, [element('o:idmap', { 'v:ext': 'edit', data: sheetNumber })])],
    )
  const kind = '_x0000_t202',
    hasKind = elementsOf(base).some((e) => e.name === 'v:shapetype' && attribute(e, 'id') === kind)
  const type = element(
    'v:shapetype',
    { id: kind, coordsize: '21600,21600', 'o:spt': 202, path: 'm,l,21600r21600,l21600,xe' },
    [element('v:stroke', { joinstyle: 'miter' }), element('v:path', { gradientshapeok: 't', 'o:connecttype': 'rect' })],
  )
  const noted = elementsOf(base).filter((e) => e.name === 'v:shape' && dataOf(e) !== undefined),
    byPlace = new Map(
      noted.map((s): readonly [string, Element] => {
        const d = dataOf(s)
        return [`${columnLetters(shown(d, 'x:Column') + 1)}${shown(d, 'x:Row') + 1}`, s]
      }),
    )
  const ids = new Set(elementsOf(base).map((e) => attribute(e, 'id'))),
    block = Number((attribute(child(child(base, 'o:shapelayout'), 'o:idmap'), 'data') ?? '').split(',')[0])
  let n = (block > 0 ? block : sheetNumber) * 1024 + 1
  const nextId = (): string => {
    while (ids.has(`_x0000_s${n}`)) n++
    ids.add(`_x0000_s${n}`)
    return `_x0000_s${n}`
  }
  const shapes = places.map((p) => {
    const same = p.was === undefined ? undefined : byPlace.get(p.was)
    return same === undefined
      ? element(
          'v:shape',
          {
            id: nextId(),
            type: `#${kind}`,
            style:
              'position:absolute;margin-left:60pt;margin-top:1.5pt;width:180pt;height:80pt;z-index:1;visibility:hidden',
            fillcolor: 'infoBackground [80]',
            strokecolor: 'none [81]',
            'o:insetmode': 'auto',
          },
          [
            element('v:fill', { color2: 'infoBackground [80]' }),
            element('v:shadow', { color: 'none [81]', obscured: 't' }),
            element('v:path', { 'o:connecttype': 'none' }),
            element('v:textbox', { style: 'mso-direction-alt:auto' }, [element('div', { style: 'text-align:left' })]),
            element('x:ClientData', { ObjectType: 'Note' }, [
              element('x:MoveWithCells'),
              element('x:SizeWithCells'),
              element('x:Anchor', {}, [anchorText(p.row, p.column)]),
              element('x:AutoFill', {}, ['False']),
              element('x:Row', {}, [String(p.row - 1)]),
              element('x:Column', {}, [String(p.column - 1)]),
            ]),
          ],
        )
      : movedShape(same, p)
  })
  const others = elementsOf(base).filter((e) => !noted.includes(e))
  return writeXml(
    { ...base, children: [...others, ...(hasKind || shapes.length === 0 ? [] : [type]), ...shapes] },
    false,
  )
}
