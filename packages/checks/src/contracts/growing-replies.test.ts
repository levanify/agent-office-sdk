import { Result } from 'effect'
import { readAs, actionClient, sessionFor } from '@office/core'
import { Contract } from '@office/server'
import { expect, it } from 'vitest'

type Fields = Readonly<Record<string, unknown>>
const about = { id: 'f_1', revision: 1, request: 'q_1', seen: 'q_1.2', generation: 'g1' }
const colour = '#112233'
const sides = { top: null, bottom: null, left: null, right: null }
const cell = (more: Fields): Fields => ({ state: 'calculated', value: 2, formula: '=1+1', ...more })
const outline = (more: Fields): Fields => ({
  ...about,
  type: 'spreadsheet',
  what: 'outline',
  outline: [{ place: 'Cost', title: 'Function', ...more }],
})
const cells = (more: Fields): Fields => ({
  ...about,
  type: 'spreadsheet',
  what: 'content',
  range: 'Sheet1!A1',
  cells: [[cell(more)]],
})
const object = (more: Fields): Fields => ({
  ...about,
  type: 'document',
  what: 'object',
  objects: [{ id: 'k_1', place: 'paragraph 1', kind: 'paragraph', text: 'North', ...more }],
})
const run = { from: 0, to: 1, font: 'Arial', size: 10, bold: false, italic: false }
const picture = {
  paragraph: 'k_1',
  width: 8,
  height: 6,
  rotation: 0,
  wrap: 'inline',
  crop: { top: 0, bottom: 0, left: 0, right: 0 },
}
const span = { table: 'k_2', anchor: 'A1', rowSpan: 1, columnSpan: 1 }
const format = { width: 7, columnWidths: [7], vertical: 'top', alignment: 'left', fill: null, borders: sides }
const registered = {
  package: 'Sales',
  version: 1,
  parameters: [{ name: 'price', type: 'number' }],
  returns: 'number',
  functions: ['ROUND'],
  limits: { parameters: 8, characters: 512, tokens: 128 },
}
const named = { name: 'Cost', parameters: ['price'], parts: ['LAMBDA(price,price)'] }
const step = { operation: '+', left: 2, right: 2, result: 4 }
const explained = (more: Fields): Fields =>
  object({ cell: cell({ evaluation: { state: 'complete', steps: [{ ...step, ...more }] } }) })
const source = { key: 'report', author: 'K. Lee', year: 2026, title: 'Results', style: 'key' }
const choice = {
  options: [
    { value: 'a', label: 'A' },
    { value: 'b', label: 'B' },
  ],
  selected: 'a',
  status: false,
}
const note = { kind: 'footnote', section: 1, reference: 'k_1', offset: 0, format: 'decimal', start: 1, restart: 'page' }
const node = { id: 1, kind: 'rect', box: { x: 0, y: 0, width: 20, height: 20 }, text: 'A', fill: null, stroke: null }
const canvas = (more: Fields): Fields => ({
  kind: 'canvas',
  paragraph: 'k_1',
  canvas: { nodes: [{ ...node, ...more }], connectors: [] },
})
const frame = { x: 0, y: 0, width: 5, height: 5, rotation: 0, flipH: false, flipV: false }
const placed = { crop: { left: 0, top: 0, right: 0, bottom: 0 }, frame }
const later = { later: 1 }
const grown: readonly (readonly [string, Fields, Fields])[] = [
  [
    'fixed array',
    cells({ fixedArray: { origin: 'A1', range: 'A1' } }),
    cells({ fixedArray: { origin: 'A1', range: 'A1', ...later } }),
  ],
  [
    'iteration',
    cells({ iteration: { state: 'limit', rounds: 4 } }),
    cells({ iteration: { state: 'paused', rounds: 4 } }),
  ],
  ['range access', cells({ rangeAccess: 'allowed' }), cells({ rangeAccess: 'requestable' })],
  ['named function', outline({ namedFunction: named }), outline({ namedFunction: { ...named, ...later } })],
  [
    'registered function',
    outline({ registeredFunction: registered }),
    outline({ registeredFunction: { ...registered, returns: 'date' } }),
  ],
  [
    'registered call',
    outline({ registeredFunction: registered }),
    outline({ registeredFunction: { ...registered, functions: ['MEDIAN'] } }),
  ],
  ['calculation step', explained({}), explained({ operation: '&' })],
  ['calculation error', explained({ right: { error: '#REF!' } }), explained({ right: { error: '#PYTHON!' } })],
  [
    'missing explanation',
    object({ cell: cell({ evaluation: { state: 'unavailable', reason: 'limit' } }) }),
    object({ cell: cell({ evaluation: { state: 'unavailable', reason: 'moved' } }) }),
  ],
  ['publication', object({ publications: [source] }), object({ publications: [{ ...source, style: 'numbered' }] })],
  [
    'subject mark',
    object({ subjectMarks: [{ levels: ['Tax'], name: '_Idxa1' }] }),
    object({ subjectMarks: [{ levels: ['Tax'], name: '_Idxa1', ...later }] }),
  ],
  ['subject order', object({ subjectCollation: 'en' }), object({ subjectCollation: 'fr' })],
  ['raised run', object({ runs: [{ ...run, raised: 'super' }] }), object({ runs: [{ ...run, raised: 'small' }] })],
  [
    'line numbers',
    object({ lineNumbers: { step: 1, start: 1, restart: 'page', suppressed: false } }),
    object({ lineNumbers: { step: 1, start: 1, restart: 'chapter', suppressed: false } }),
  ],
  [
    'table cell',
    object({ documentCell: { ...span, format } }),
    object({ documentCell: { ...span, format: { ...format, vertical: 'baseline' } } }),
  ],
  ['picture wrap', object({ documentPicture: picture }), object({ documentPicture: { ...picture, wrap: 'overlap' } })],
  [
    'equation',
    object({ equations: [{ index: 1, offset: 0, expression: 'x', mathStyle: 'inline' }] }),
    object({ equations: [{ index: 1, offset: 0, expression: 'x', mathStyle: 'numbered' }] }),
  ],
  ['note', object({ documentNote: note }), object({ documentNote: { ...note, kind: 'sidenote' } })],
  [
    'bookmark',
    object({ bookmark: { name: 'Tax', links: [], missing: true } }),
    object({ bookmark: { name: 'Tax', links: [], missing: true, ...later } }),
  ],
  [
    'choice',
    object({ documentControl: choice }),
    object({ documentControl: { ...choice, options: [{ value: 'a', label: 'A', ...later }, ...choice.options] } }),
  ],
  [
    'form access',
    object({ documentControl: { ...choice, access: 'fill' } }),
    object({ documentControl: { ...choice, access: 'sign' } }),
  ],
  [
    'Word field state',
    object({ wordFields: [{ code: 'PAGE', cached: '1', state: 'layout' }] }),
    object({ wordFields: [{ code: 'PAGE', cached: '1', state: 'remote' }] }),
  ],
  [
    'template slot',
    object({ slot: { name: 'client', type: 'text', state: 'empty' } }),
    object({ slot: { name: 'client', type: 'picture', state: 'empty' } }),
  ],
  ['drawing', object({ documentDrawing: canvas({}) }), object({ documentDrawing: canvas({ kind: 'hexagon' }) })],
  [
    'picture effect',
    object({ picture: { ...placed, rendition: 'svg' } }),
    object({ picture: { ...placed, rendition: 'avif' } }),
  ],
  [
    'diagram',
    object({ diagram: { layout: 'down', nodes: [{ id: 1, parent: null, text: 'A' }] } }),
    object({ diagram: { layout: 'radial', nodes: [{ id: 1, parent: null, text: 'A' }] } }),
  ],
  [
    'connector',
    object({ connector: { start: { x: 0, y: 0 }, end: { x: 1, y: 1 } } }),
    object({ connector: { start: { x: 0, y: 0, ...later }, end: { x: 1, y: 1 } } }),
  ],
  [
    'shape fill',
    object({
      shapePaint: {
        fill: {
          kind: 'gradient',
          shape: 'line',
          angle: 0,
          stops: [
            { at: 0, colour, opacity: 1 },
            { at: 1, colour, opacity: 1 },
          ],
          editable: true,
        },
      },
    }),
    object({
      shapePaint: {
        fill: {
          kind: 'gradient',
          shape: 'mesh',
          angle: 0,
          stops: [
            { at: 0, colour, opacity: 1 },
            { at: 1, colour, opacity: 1 },
          ],
          editable: true,
        },
      },
    }),
  ],
]
it.each(grown)(
  'C09 lets a released client read a later %s while the server refuses to send it unpublished',
  async (_name, now, next) => {
    const contract = new Contract()
    const read = (reply: Fields): Promise<unknown> => actionClient(async () => reply).act('fetch', { id: 'f_1' })
    expect(await read(now)).toEqual(now)
    expect(contract.check('fetch', now)).toEqual([])
    expect(await read(next)).toEqual(next)
    expect(contract.check('fetch', next)).not.toEqual([])
  },
)
it('C09 gives one reply that can grow for every set of installed session controls [cap:GATE-527] [cap:ACTION-SESSION]', () => {
  const { revision, ...answer } = about
  const opened = { ...answer, session: 's_1', sequence: 1, expires: '2026-12-23T00:00:00Z' }
  const people = [{ name: 'Mia' }]
  const filters = { action: 'spreadsheet.filterView', revision: 1, views: [], canUndo: false, canRedo: false }
  const folds = { revision: 1, visible: [], folded: [], canUndo: false, canRedo: false }
  const accepts = (installed: readonly string[], fields: Fields): boolean =>
    Result.isSuccess(readAs(sessionFor(new Set(installed)).reply, { ...opened, ...fields }))
  for (const installed of [['spreadsheet'], ['spreadsheet', 'document'], ['spreadsheet', 'deck', 'document']]) {
    expect(accepts(installed, { status: 'active', screen: filters, later: 1 })).toBe(true)
    expect(accepts(installed, { status: 'selecting', revision, people })).toBe(true)
    expect(accepts(installed, { status: 'selecting', revision, people, screen: filters })).toBe(false)
    expect(accepts(installed, { status: 'left', revision })).toBe(true)
    expect(accepts(installed, { status: 'left', revision, people })).toBe(false)
    expect(accepts(installed, { status: 'active', people })).toBe(false)
    expect(accepts(installed, { status: 'left', revision, others: 1 })).toBe(false)
  }
  expect(accepts(['document'], { status: 'closed', screen: folds })).toBe(true)
  expect(accepts(['document'], { status: 'closed' })).toBe(false)
  expect(accepts(['document'], { status: 'selecting', revision, people })).toBe(true)
  const show = { status: 'waiting', screen: { slide: 'Slide 1', black: false } }
  expect(accepts(['deck', 'document'], show)).toBe(false)
  expect(accepts(['deck', 'document'], { ...show, pending: { action: 'next' } })).toBe(true)
})
