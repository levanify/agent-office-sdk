import { isRefusal, LocalSession } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot, read } from '../public.ts'
import { done } from '../layout/section-widths.cases.ts'

const png =
  'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='
const host = {
  context: () => ({
    ...shelfContext(),
    upload: (id: string) => (id === 'u_plot' ? Uint8Array.from(atob(png), (c) => c.charCodeAt(0)) : undefined),
  }),
}
interface Edit {
  readonly edit: string
  readonly [field: string]: unknown
}
interface Turn {
  readonly given: readonly Edit[]
  readonly change: readonly Edit[]
  readonly at: readonly string[]
  readonly before: readonly unknown[]
  readonly after: readonly unknown[]
}
const lines = (...texts: readonly string[]): Edit => ({
  edit: 'insertBlocks',
  where: 'end',
  blocks: texts.map((paragraph) => ({ paragraph })),
})
const grid: Edit = {
  edit: 'addTable',
  where: 'end',
  headingRows: 0,
  totalRow: false,
  columnWidths: [120, 120],
  content: [
    ['Item', 'Sum'],
    ['North', '4'],
  ],
}
function turns({ given, change, at }: Turn) {
  const session = new LocalSession(doc, doc.empty('Turns'), host)
  done(session.applyBatch(given))
  const seen = (saved = done(session.save())) =>
    at.map((place) => {
      const part = read(openSnapshot(saved), { what: 'object', place, role: 'editor', after: undefined, limit: 20 })
      if (isRefusal(part)) return part.refused
      const objects = part.objects ?? []
      return /^(?:picture|chart) /.test(place) ? objects.filter((item) => item.kind !== 'paragraph') : objects
    })
  const original = seen()
  done(session.applyBatch(change))
  const changed = seen()
  done(session.undo())
  const undone = seen()
  done(session.redo())
  const redone = seen()
  const bytes = done(done(documents.open(done(session.save()), host)).exportOffice()).bytes
  const reopened = seen(done(done(documents.importOffice(bytes, 'Turns.docx', host)).save()))
  return { original, changed, undone, redone, reopened }
}

it('W03 undoes and redoes the width, fill and shared edge of a cell in one step [cap:DO-31]', () => {
  const border = { width: 2, colour: '#325784' }
  const turn: Turn = {
    given: [grid],
    at: ['table 1 A2', 'table 1 B2'],
    before: [
      [{ documentCell: { format: { width: 120, vertical: 'top', fill: '#F3F5F8' } } }],
      [{ documentCell: { format: { width: 120 } } }],
    ],
    change: [
      { edit: 'setTableLayout', table: 'table 1', columnWidths: [90, null] },
      {
        edit: 'setTableCells',
        table: 'table 1',
        cells: 'A2',
        style: { vertical: 'middle', fill: '#DDEEFF', borders: { right: border } },
      },
    ],
    after: [
      [{ documentCell: { format: { width: 90, vertical: 'middle', fill: '#DDEEFF', borders: { right: border } } } }],
      [{ documentCell: { format: { width: 120, borders: { left: border } } } }],
    ],
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
it('W03 undoes and redoes repeated heading rows and the split rule of a table [cap:DO-32]', () => {
  const flow = (headingRows: number, rowsMayBreak: boolean) => [
    [{ documentCell: { flow: { headingRows, rowsMayBreak } } }],
  ]
  const turn: Turn = {
    given: [grid],
    at: ['table 1 A2'],
    before: flow(0, false),
    change: [{ edit: 'setTableLayout', table: 'table 1', headingRows: 1, rowsMayBreak: true }],
    after: flow(1, true),
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
const pictured: readonly Edit[] = [
  lines('Prices moved across all regions during the quarter.'),
  {
    edit: 'addPicture',
    where: { in: 'paragraph 1', behind: 'Prices' },
    upload: 'u_plot',
    description: 'Chart sample',
    width: 80,
    height: 60,
  },
]
const picture = (facts: Readonly<Record<string, unknown>>) => [[{ kind: 'picture', documentPicture: facts }]]
it('W01 undoes and redoes the size of an inline picture without moving its anchor [cap:DO-37]', () => {
  const turn: Turn = {
    given: pictured,
    at: ['picture 1'],
    before: picture({ width: 80, height: 60, wrap: 'inline' }),
    change: [{ edit: 'setPosition', shapes: ['picture 1'], width: 120 }],
    after: picture({ width: 120, height: 90, wrap: 'inline' }),
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
it('W01 undoes and redoes a crop, a rotation and the wrap of a picture together [cap:DO-38]', () => {
  const turn: Turn = {
    given: pictured,
    at: ['picture 1'],
    before: picture({ width: 80, height: 60, wrap: 'inline', rotation: 0 }),
    change: [
      { edit: 'cropPicture', picture: 'picture 1', left: 0.25 },
      { edit: 'setPosition', shapes: ['picture 1'], wrap: 'square', rotation: 45 },
    ],
    after: picture({ width: 60, height: 60, wrap: 'square', rotation: 45, crop: { left: 0.25 } }),
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
it('W01 undoes and redoes the text and place of a shape together with its connector [cap:DO-39]', () => {
  const first = {
      id: 30,
      kind: 'textBox',
      box: { x: 10, y: 6, width: 100, height: 40 },
      text: 'Orders',
      fill: 'DBECFF',
      stroke: '174C87',
    },
    second = { ...first, id: 50, box: { x: 220, y: 6, width: 80, height: 40 }, text: 'Ship' },
    connectors = [
      { id: 70, from: { node: 30, side: 'right' }, to: { node: 50, side: 'left' }, colour: '345678', arrow: true },
    ]
  const drawn = (node: typeof first) => ({ nodes: [node, second], connectors })
  const planned = { ...first, text: 'Plan', box: { ...first.box, x: 30, y: 26 } }
  const shown = (node: typeof first) => [[{ documentDrawing: { kind: 'canvas', canvas: drawn(node) } }]]
  const turn: Turn = {
    given: [
      lines('Lead time'),
      { edit: 'drawing', at: 'paragraph 1', change: { kind: 'create', canvas: drawn(first) } },
    ],
    at: ['picture 1'],
    before: shown(first),
    change: [{ edit: 'drawing', at: 'picture 1', change: { kind: 'replace', canvas: drawn(planned) } }],
    after: shown(planned),
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
it('W01 undoes and redoes the values behind a chart and keeps them in Word [cap:DO-41]', () => {
  const data = (north: number) => ({ labels: ['North', 'South'], series: [{ name: 'Sales', values: [north, 415] }] })
  const chart = (north: number) => {
    const text: unknown = expect.stringContaining(`A column chart: Plan\nLabel | Sales\nNorth | ${north}\nSouth | 415`)
    return [[{ kind: 'chart', text }]]
  }
  const turn: Turn = {
    given: [lines('Plan'), { edit: 'addChart', kind: 'column', where: 'end', title: 'Plan', data: data(210) }],
    at: ['chart 1'],
    before: chart(210),
    change: [{ edit: 'setChartData', chart: 'chart 1', data: data(783) }],
    after: chart(783),
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
it('W05 undoes and redoes a footnote put before another and renumbers both each time [cap:DO-44]', () => {
  const note = (label: string, text: string) => [{ kind: 'footnote', text, documentNote: { label } }]
  const turn: Turn = {
    given: [lines('Sales', 'Cost'), { edit: 'addFootnote', at: 'paragraph 2', text: 'Later' }],
    at: ['footnote 1', 'footnote 2'],
    before: [note('1', 'Later'), 'invalid'],
    change: [{ edit: 'addFootnote', at: 'paragraph 1', text: 'Earlier' }],
    after: [note('1', 'Earlier'), note('2', 'Later')],
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
it('W09 undoes and redoes a renamed bookmark together with the move of its paragraph [cap:DO-46]', () => {
  const marked = (name: string, first: string) => [[{ text: first }], [{ bookmark: { name, from: 4, to: 9 } }]]
  const turn: Turn = {
    given: [
      lines('Report', 'Net sales', 'Appendix'),
      { edit: 'bookmark', at: 'paragraph 2', name: 'Sales', part: { find: 'sales' } },
      { edit: 'setHyperlink', at: 'paragraph 1', to: 'bookmark Sales' },
    ],
    at: ['paragraph 1', 'bookmarks'],
    before: marked('Sales', 'Report'),
    change: [
      { edit: 'bookmark', name: 'Sales', rename: 'Turnover' },
      { edit: 'moveBlocks', blocks: ['paragraph 2'], where: 'start' },
    ],
    after: marked('Turnover', 'Net sales'),
  }
  const seen = turns(turn)
  expect(seen).toMatchObject({ original: turn.before, changed: turn.after, reopened: turn.after })
  expect([seen.undone, seen.redone]).toEqual([seen.original, seen.changed])
})
