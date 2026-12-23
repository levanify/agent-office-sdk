import { board } from '@office/board'
import { OpenArtifact, Recorded, type ArtifactType, type Context, type RawEdit } from '@office/core'
import { records } from '@office/table'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { contextFrom, settling } from '../documents/sample-document.ts'

const frame = { edit: 'addFrame', label: 'North', x: 0, y: 0, width: 160, height: 120, clip: true }
const pair = [frame, { ...frame, x: 160, label: 'South' }]
const branch = { edit: 'addBranch', id: 'b_1', parent: null, position: 0, label: 'Draft' }
const grid = {
  edit: 'setBoardTable',
  id: 'b_1',
  columns: [
    { id: 'c_1', label: 'City', width: 80 },
    { id: 'c_2', label: 'Orders', width: 110 },
  ],
  rows: [
    { id: 'r_1', height: 35, cells: ['East', 12] },
    { id: 'r_2', height: 25, cells: ['West', 20] },
  ],
}
const picture = { edit: 'insertPicture', upload: 'u_logo', x: 0, y: 0, width: 120, label: 'Photo' }
const stroke = {
  edit: 'drawStroke',
  colour: '#102040',
  width: 4,
  samples: [
    { x: 0, y: 0, pressure: 1 },
    { x: 20, y: 10, pressure: 0.5 },
  ],
}
const edge = {
  edit: 'connectFrames',
  from: { id: 'b_1', side: 'right' },
  to: { id: 'b_2', side: 'left' },
  label: 'Next',
}
const field = { id: 'f_1', kind: 'text', label: 'Name', required: true }
const table = { edit: 'createTable', label: 'Plan', fields: [field] }
const row = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'East' }] }
const choice = {
  ...table,
  fields: [
    {
      ...field,
      kind: 'choice',
      options: [
        { id: 'o_1', label: 'Blue' },
        { id: 'o_2', label: 'Gold' },
      ],
      multiple: false,
    },
  ],
}
const tasks = {
  ...table,
  fields: [
    { ...field, kind: 'date', label: 'Start' },
    { ...field, id: 'f_2', kind: 'date', label: 'Finish' },
  ],
}
const days = (start: string, end: string) => [
  { field: 'f_1', display: start },
  { field: 'f_2', display: end },
]
const task = { ...row, values: days('2024-02-28', '2024-02-29') }
const form = { edit: 'createForm', table: 't_1', label: 'Intake', questions: [{ field: 'f_1', required: true }] }
const twoTables = [table, { ...table, label: 'Tasks' }]
const relation = { edit: 'createRelation', sourceTable: 't_1', targetTable: 't_2', label: 'Tasks' }
type Input = Readonly<Record<string, unknown>>
type Case = readonly [name: string, setup: readonly RawEdit[], missing: Input, overrides?: Input, duplicate?: Input]
function comments(before: readonly RawEdit[], at: string, id: string): readonly Case[] {
  const setup = [...before, { edit: 'addComment', at, text: 'Draft' }]
  return ['replyToComment', 'editComment', 'resolveComment', 'deleteComment'].map((name) => [
    name,
    setup,
    { comment: 'm_absent' },
    { comment: id },
  ])
}
const missingFrame = { id: 'b_absent' }
const boardCases: readonly Case[] = [
  ['arrangeFrames', pair, { ids: ['b_1', 'b_absent'] }, {}, { ids: ['b_1', 'b_1'] }],
  ['resizeLane', pair, { lanes: ['b_1', 'b_absent'] }, {}, { lanes: ['b_1', 'b_1'] }],
  ['connectFrames', pair, { from: { id: 'b_absent', side: 'right' } }, {}, { to: edge.from }],
  ['reconnectFrames', [...pair, edge], { id: 'e_absent' }, { id: 'e_3' }, { to: edge.from }],
  ['stackFrame', pair, missingFrame, {}, { relativeTo: 'b_2' }],
  ['reparentFrame', pair, missingFrame, { parent: 'b_2' }, { parent: 'b_1' }],
  ['addComment', [frame], { at: 'b_absent/0.25/0.5' }],
  ...comments([frame], 'b_1/0.25/0.5', 'm_2'),
  ['moveBranch', [frame, branch, { ...branch, position: 1, label: 'Send' }], missingFrame, { position: 1 }],
  ['resizePicture', [picture], missingFrame],
  ['setInkPoint', [stroke], missingFrame, { x: 14, y: 4, pressure: 0.25 }],
  ['plotBoardTable', [frame, grid], missingFrame, {}, { labels: 'c_2' }],
  [
    'setBoardTable',
    [frame],
    missingFrame,
    {},
    {
      rows: [
        { id: 'r_1', height: 24, cells: ['East'] },
        { id: 'r_1', height: 24, cells: ['West'] },
      ],
    },
  ],
  [
    'bindRecords',
    [frame],
    missingFrame,
    {},
    { binding: { source: 'a_A', table: 't_1', group: 'f_1', order: 'f_2', measure: null, fields: ['f_1', 'f_1'] } },
  ],
  ...['setBoardCell', 'resizeBoardRow'].map((name): Case => [name, [frame, grid], missingFrame]),
  ...['bindSheet', 'setCalendar', 'addBranch', 'styleFrame', 'hideFrame', 'lockFrame', 'moveFrame', 'renameFrame'].map(
    (name): Case => [name, [frame], missingFrame],
  ),
]
const missingTable = { table: 't_absent' }
const repeatedValues = { values: [...row.values, ...row.values] }
const repeatedQuestions = { questions: [...form.questions, ...form.questions] }
const dependency = { kind: 'finishToStart', from: 'r_2', to: 'r_3', lag: 1 }
const calculated = { id: 'd_1', label: 'Count', kind: 'count', relation: 'l_3' }
const recordCases: readonly Case[] = [
  ['addComment', [table, row], { at: 't_1/r_absent' }],
  ...comments([table, row], 't_1/r_2', 'm_3'),
  ['moveRecord', [table, row, row], { record: 'r_absent' }],
  [
    'collapseRecord',
    [table, row, row, { edit: 'moveRecord', table: 't_1', record: 'r_3', parent: 'r_2', position: 0 }],
    { record: 'r_absent' },
  ],
  ['renameOption', [choice], { option: 'o_absent' }],
  ['syncRecord', [table], missingTable, {}, repeatedValues],
  ['addRecord', [table], missingTable, {}, repeatedValues],
  ['setField', [table, row], { record: 'r_absent' }, { record: 'r_2' }],
  ['deleteRecord', [table, row], { record: 'r_absent' }, { record: 'r_2' }],
  ['createForm', [table], missingTable, {}, repeatedQuestions],
  ['reviseForm', [table, form], { form: 'm_absent' }, { form: 'm_2' }, repeatedQuestions],
  ['submitForm', [table, form], { form: 'm_absent' }, { form: 'm_2' }, { answers: repeatedValues.values }],
  ['createRelation', twoTables, { targetTable: 't_absent' }],
  [
    'setLinks',
    [...twoTables, row, { ...row, table: 't_2' }, relation],
    { targets: ['r_absent'] },
    { relation: 'l_5', source: 'r_3', targets: ['r_4'] },
    { targets: ['r_4', 'r_4'] },
  ],
  [
    'setCalculations',
    [...twoTables, relation],
    missingTable,
    { columns: [calculated] },
    { columns: [calculated, calculated] },
  ],
  [
    'setDependencies',
    [tasks, task, task],
    { links: [{ ...dependency, to: 'r_absent' }] },
    {},
    { links: [dependency, dependency] },
  ],
  ['freezeBaseline', [tasks, task, task], missingTable, {}, { end: 'f_1' }],
]
const earlier: Readonly<Record<string, readonly Input[]>> = {
  renameOption: [{ field: 'f_1', display: 'o_1' }],
  setDependencies: days('2024-01-01', '2024-01-02'),
  freezeBaseline: days('2024-01-01', '2024-01-02'),
}
function author(prefix: string): Context {
  let n = 0
  return { ...contextFrom('tester', prefix === 'peer' ? 'u_peer' : 'u_one'), ids: { next: () => prefix + String(++n) } }
}
function run<R, W extends R>(
  type: ArtifactType<string, R, W>,
  cases: readonly Case[],
  creates: readonly string[],
  mode: 'insert' | 'reject',
) {
  expect([...cases.map(([name]) => name), ...creates].sort()).toEqual(type.edits.map(({ name }) => name).sort())
  const problems: string[] = []
  for (const [name, setup, missing, overrides, duplicate] of cases) {
    const input = z.record(z.string(), z.unknown()).parse(type.listed(name)?.example)
    const edit = { ...input, ...overrides, edit: name }
    const file = new OpenArtifact(type, type.empty('Source'))
    expect(file.request(setup, author(''), settling), name).not.toHaveProperty('refusal')
    const snapshot = file.save()
    const result = file.request([edit], author('mine'), settling)
    if ('refusal' in result) throw Error(name + ': ' + result.refusal.message)
    if (mode === 'reject') {
      const attempts: readonly (readonly [string, Uint8Array, RawEdit])[] = [
        ['missing', snapshot, { ...edit, ...missing }],
        ['foreign', type.empty('Elsewhere'), edit],
        ...(duplicate === undefined ? [] : [['duplicate', snapshot, { ...edit, ...duplicate }] as const]),
      ]
      for (const [kind, before, attempt] of attempts) {
        const other = new OpenArtifact(type, before)
        const candidate = Object.fromEntries(Object.entries(attempt).filter(([key]) => key !== 'edit'))
        expect(type.listed(name)?.input.safeParse(candidate).success, name + ' ' + kind).toBe(true)
        const response = other.request([attempt], author('mine'), settling)
        if (
          !('refusal' in response) ||
          (kind === 'duplicate' && response.refusal.refused !== 'invalid') ||
          !Buffer.from(other.save()).equals(before)
        )
          problems.push(name + ' ' + kind)
      }
      continue
    }
    const other = new OpenArtifact(type, snapshot)
    const peer = author('peer')
    const prefix: readonly RawEdit[] =
      type.name === 'board'
        ? [
            { ...frame, label: 'Earlier' },
            { edit: 'stackFrame', id: 'b_peer1', relativeTo: 'b_1', position: 'below' },
          ]
        : [
            { ...row, values: earlier[name] ?? [{ field: 'f_1', display: 'Earlier' }] },
            { edit: 'moveRecord', table: 't_1', record: 'r_peer1', parent: null, position: 0 },
          ]
    for (const step of prefix) {
      const inserted = other.request([step], peer, settling)
      if ('refusal' in inserted) throw Error(name + ' ' + step.edit + ': ' + inserted.refusal.message)
    }
    const shifted = other.save()
    const ref = new OpenArtifact(type, shifted)
    expect(ref.request([edit], author('mine'), settling), name).not.toHaveProperty('refusal')
    const applied = other.accept(Recorded.parse(JSON.parse(JSON.stringify(result))).edits, settling)
    if (['stackFrame', 'moveRecord', 'collapseRecord', 'deleteRecord', 'freezeBaseline'].includes(name)) {
      expect(applied, name).toMatchObject({ refusal: { refused: 'changed_since' } })
      expect(other.save(), name).toEqual(shifted)
      expect(other.request([edit], author('mine'), settling), name).not.toHaveProperty('refusal')
      const saved = other.save()
      if (name === 'stackFrame') expect([...board.open(saved).frames.keys()]).toEqual(['b_peer1', 'b_2', 'b_1'])
      else {
        const [first] = records.open(saved).tables.values()
        if (first === undefined) throw Error('Missing table')
        const rows = [...first.rows.values()]
        const placement = (key: string) => rows.find(({ id }) => id === key)?.placement
        expect(placement('r_peer1')).toMatchObject({ position: 0, parent: null })
        if (name === 'deleteRecord') expect(rows.map(({ id }) => id)).toEqual(['r_peer1'])
        if (name === 'moveRecord') expect(placement('r_3')?.parent).toBe('r_2')
        if (name === 'freezeBaseline')
          expect(first.planning?.baseline?.items.map(({ id, start }) => [id, start])).toEqual([
            ['r_2', '2024-02-28'],
            ['r_3', '2024-02-28'],
            ['r_peer1', '2024-01-01'],
          ])
        if (name === 'collapseRecord') expect(placement('r_2')?.collapsed).toBe(true)
      }
    } else if ('refusal' in applied) problems.push(name + ' ' + applied.refusal.message)
    if (!Buffer.from(other.save()).equals(ref.save())) problems.push(name + ' state')
  }
  return problems
}
const creates = ['addFrame', 'insertPicture', 'drawStroke', 'insertDiagram', 'importFlow', 'importDiagram']
it('A04 follows Board targets after a frame insertion and retries conflicting stack order [cap:ACTION-EDIT]', () =>
  expect(run(board, boardCases, creates, 'insert')).toEqual([]))
it('A11 refuses missing, repeated and foreign Board targets [cap:ACTION-EDIT]', () =>
  expect(run(board, boardCases, creates, 'reject')).toEqual([]))
it('A04 follows record targets after row insertion and retries conflicting outline order [cap:ACTION-EDIT]', () =>
  expect(run(records, recordCases, ['createTable'], 'insert')).toEqual([]))
it('A11 refuses missing, repeated and foreign record targets [cap:ACTION-EDIT]', () =>
  expect(run(records, recordCases, ['createTable'], 'reject')).toEqual([]))
it('A04 deletes the original record after insertion without an outline rewrite [cap:CMD-RECORDS-DELETE-RECORD]', () => {
  const source = new OpenArtifact(records, records.empty('Source'))
  expect(source.request([table, row], author(''), settling)).not.toHaveProperty('refusal')
  const peer = new OpenArtifact(records, source.save())
  const deletion = source.request([{ edit: 'deleteRecord', table: 't_1', record: 'r_2' }], author('mine'), settling)
  if ('refusal' in deletion) throw Error(deletion.refusal.message)
  expect(peer.request([row], author('0peer'), settling)).not.toHaveProperty('refusal')
  const ids = () => {
    const [current] = records.open(peer.save()).tables.values()
    if (current === undefined) throw Error('Missing table')
    return [...current.rows.keys()]
  }
  expect(ids()).toEqual(['r_0peer1', 'r_2'])
  expect(peer.accept(Recorded.parse(JSON.parse(JSON.stringify(deletion))).edits, settling)).not.toHaveProperty(
    'refusal',
  )
  expect(ids()).toEqual(['r_0peer1'])
})
it('A11 refuses duplicate field identifiers while creating a table [cap:CMD-RECORDS-CREATE-TABLE]', () => {
  const file = new OpenArtifact(records, records.empty('Source'))
  const saved = file.save()
  expect(
    file.request([{ ...table, fields: [field, { ...field, label: 'Other' }] }], author(''), settling),
  ).toMatchObject({ refusal: { refused: 'invalid' } })
  expect(file.save()).toEqual(saved)
  expect(file.request([table], author(''), settling)).not.toHaveProperty('refusal')
})
it('A11 refuses inaccessible picture uploads and duplicate or absent diagram nodes [cap:CMD-BOARD-INSERT-PICTURE] [cap:CMD-BOARD-INSERT-DIAGRAM]', () => {
  const file = new OpenArtifact(board, board.empty('Source'))
  const saved = file.save()
  const item = { key: 'A', label: 'Account' }
  const diagram = { edit: 'insertDiagram', kind: 'class', x: 0, y: 0, participants: [item], relations: [] }
  const peer = author('peer')
  for (const edit of [
    { ...picture, upload: 'u_absent' },
    picture,
    { ...diagram, participants: [item, item] },
    { ...diagram, relations: [{ from: 'A', to: 'B', kind: 'association', label: 'Owns' }] },
  ]) {
    expect(file.request([edit], { ...peer, upload: () => undefined }, settling)).toHaveProperty('refusal')
    expect(file.save()).toEqual(saved)
  }
  expect(file.request([picture, diagram], author(''), settling)).not.toHaveProperty('refusal')
})
