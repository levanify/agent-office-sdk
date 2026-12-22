import type { ArtifactType, Context, RawEdit } from '@office/core'
import { shelfContext } from '@office/draw'
import { z } from 'zod'
import type { Trials } from './every-edit.ts'

export const frame = { edit: 'addFrame', label: 'Pending', x: 900, y: 0, width: 100, height: 90, clip: true }
export const table = {
  edit: 'createTable',
  label: 'Pending',
  fields: [{ id: 'f_1', kind: 'text', label: 'Name', required: true }],
}
const first = { ...frame, label: 'One', x: 0, width: 320, height: 200 }
const second = { ...first, label: 'Two', x: 320 }
const note = { edit: 'addComment', at: 'b_1/0.25/0.5', text: 'Note' }
const grid = {
  edit: 'setBoardTable',
  id: 'b_1',
  columns: [
    { id: 'c_1', label: 'City', width: 90 },
    { id: 'c_2', label: 'Cost', width: 90 },
  ],
  rows: [{ id: 'r_1', height: 24, cells: ['East', 8] }],
}
const entry = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'A' }] }
const schedule = {
  ...table,
  label: 'Tasks',
  fields: [
    { id: 'f_1', kind: 'date', label: 'Start', required: true },
    { id: 'f_2', kind: 'date', label: 'Finish', required: true },
  ],
}
const task = {
  ...entry,
  values: [
    { field: 'f_1', display: '2024-02-28' },
    { field: 'f_2', display: '2024-02-29' },
  ],
}
const person = { ...table, label: 'Team' }
const option = {
  ...person,
  fields: [
    {
      id: 'f_1',
      kind: 'choice',
      label: 'Status',
      required: true,
      multiple: false,
      options: [
        { id: 'o_1', label: 'New' },
        { id: 'o_2', label: 'Done' },
      ],
    },
  ],
}
const comment = { edit: 'addComment', at: 't_1/r_2', text: 'Note' }
const form = { edit: 'createForm', table: 't_1', label: 'Survey', questions: [{ field: 'f_1', required: true }] }
const child = { edit: 'moveRecord', table: 't_1', record: 'r_3', parent: 'r_2', position: 0 }
const tables = [person, { ...table, label: 'Tasks' }, entry, { ...entry, table: 't_2' }]
const relation = { edit: 'createRelation', sourceTable: 't_1', targetTable: 't_2', label: 'Tasks' }

function setup(edit: RawEdit, ...before: readonly RawEdit[]) {
  return { edit, before }
}
function recordExample(edit: RawEdit) {
  switch (edit.edit) {
    case 'replyToComment':
    case 'editComment':
    case 'resolveComment':
    case 'deleteComment':
      return setup({ ...edit, comment: 'm_3' }, person, entry, comment)
    case 'setDependencies':
    case 'freezeBaseline':
      return setup(edit, schedule, task, task)
    case 'renameOption':
      return setup(edit, option)
    case 'moveRecord':
      return setup(edit, person, entry, entry)
    case 'collapseRecord':
      return setup(edit, person, entry, entry, child)
    case 'setField':
    case 'deleteRecord':
      return setup({ ...edit, record: 'r_2' }, person, entry)
    case 'reviseForm':
    case 'submitForm':
      return setup({ ...edit, form: 'm_2' }, person, form)
    case 'createRelation':
      return setup(edit, ...tables)
    case 'setLinks':
      return setup({ ...edit, relation: 'l_5', source: 'r_3', targets: ['r_4'] }, ...tables, relation)
    case 'setCalculations':
      return setup(
        { ...edit, columns: [{ id: 'd_1', label: 'Number of tasks', kind: 'count', relation: 'l_5' }] },
        ...tables,
        relation,
      )
    case 'addComment':
      return setup(edit, person, entry)
    default:
      return setup(edit, person)
  }
}
function boardExample(edit: RawEdit) {
  switch (edit.edit) {
    case 'replyToComment':
    case 'editComment':
    case 'resolveComment':
    case 'deleteComment':
      return setup({ ...edit, comment: 'm_2' }, first, note)
    case 'reparentFrame':
      return setup({ ...edit, id: 'b_2', parent: 'b_1' }, first, second)
    case 'moveBranch':
      return setup(
        { ...edit, position: 1 },
        first,
        { edit: 'addBranch', id: 'b_1', label: 'A', parent: null, position: 0 },
        { edit: 'addBranch', id: 'b_1', label: 'B', parent: null, position: 1 },
      )
    case 'resizePicture':
      return setup(edit, { edit: 'insertPicture', upload: 'asset', x: 0, y: 0, width: 200, label: 'Image' })
    case 'setInkPoint':
      return setup(edit, {
        edit: 'drawStroke',
        colour: '#102040',
        width: 4,
        samples: [
          { x: 0, y: 0, pressure: 1 },
          { x: 20, y: 10, pressure: 0.5 },
        ],
      })
    case 'setBoardCell':
    case 'resizeBoardRow':
    case 'plotBoardTable':
      return setup(edit, first, grid)
    case 'reconnectFrames':
      return setup({ ...edit, id: 'e_3' }, first, second, {
        edit: 'connectFrames',
        from: { id: 'b_1', side: 'right' },
        to: { id: 'b_2', side: 'left' },
        label: 'Next',
      })
    default:
      return setup(edit, first, second)
  }
}
function context(): Context {
  let count = 0
  return {
    ...shelfContext(),
    ids: { next: () => String(++count) },
    upload: (id) =>
      id === 'asset'
        ? Buffer.from(
            'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
            'base64',
          )
        : undefined,
  }
}
export function examples<R, W extends R>(type: ArtifactType<string, R, W>): Trials {
  const sample = type.name === 'board' ? boardExample : recordExample
  const all = type.edits.map(({ name, example }) => ({
    start: 0,
    context: context(),
    ...sample({ ...z.record(z.string(), z.unknown()).parse(example), edit: name }),
  }))
  return { starts: [type.empty('Atomicity')], all, missing: [] }
}
