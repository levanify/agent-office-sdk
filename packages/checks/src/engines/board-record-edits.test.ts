import { board } from '@office/board'
import { isRefusal, LocalSession, refuse, type RawEdit, type Refusal, type SessionHost } from '@office/core'
import { records } from '@office/table'
import { expect, it } from 'vitest'
import { z } from 'zod'

function bytes(result: Uint8Array | Refusal): Uint8Array {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function open(target: 'board' | 'records', host: SessionHost, data?: Uint8Array) {
  return target === 'board'
    ? new LocalSession(board, data ?? board.empty('Plan'), host)
    : new LocalSession(records, data ?? records.empty('Plan'), host)
}

function exercise(target: 'board' | 'records', edit: string, role: 'editor' | 'commenter', setup: readonly RawEdit[], fields: Readonly<Record<string, unknown>> = {}) {
  const command = (target === 'board' ? board : records).listed(edit)
  expect(command?.role).toBe(role)
  if (command === undefined) throw new Error(edit)
  const example = z.record(z.string(), z.unknown()).parse(command.example)
  expect(command.input.safeParse(example).success).toBe(true)
  const batch = [{ ...example, ...fields, edit }]
  const image = new Uint8Array(62)
  image.set([66, 77, 62])
  image.set([54, 0, 0, 0, 40, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0], 10)
  image.set([0, 0, 255, 255, 0, 0], 54)
  let next = 0, denied = false
  const host: SessionHost = {
    context: () => ({ author: 'u_1', now: '2026-01-01T00:00:00Z', ids: { next: () => String(++next) }, linked: () => undefined, upload: id => id === 'asset' ? image : undefined }),
    guard: { allow: () => denied ? refuse('not_allowed', 'Read only') : undefined },
  }
  const session = open(target, host)
  if (setup.length > 0) expect(session.applyBatch(setup)).toMatchObject({ revision: 1 })
  const before = bytes(session.save()), initial = session.revision
  expect(session.applyBatch([{ edit }])).toMatchObject({ refused: 'invalid' })
  expect(session.editAt(initial + 1, batch)).toMatchObject({ refused: 'changed_since' })
  denied = true
  expect(session.applyBatch(batch)).toMatchObject({ refused: 'not_allowed' })
  expect(session.revision).toBe(initial)
  expect(bytes(session.save())).toEqual(before)
  denied = false
  expect(session.editAt(initial, batch)).toMatchObject({ revision: initial + 1 })
  const after = bytes(session.save())
  expect(after).not.toEqual(before)
  expect(bytes(open(target, host, after).save())).toEqual(after)
  expect(session.undo()).toMatchObject({ revision: initial + 2 })
  expect(bytes(session.save())).toEqual(before)
  expect(session.redo()).toMatchObject({ revision: initial + 3 })
  expect(bytes(session.save())).toEqual(after)
  return session.revision - initial
}

const frame = { edit: 'addFrame', label: 'Plan', x: 0, y: 0, width: 160, height: 120, clip: true }
const pair = [frame, { ...frame, x: 160 }]
const branch = { edit: 'addBranch', id: 'b_1', parent: null, position: 0, label: 'Draft' }
const grid = {
  edit: 'setBoardTable', id: 'b_1', columns: [{ id: 'c_1', label: 'City', width: 80 }, { id: 'c_2', label: 'Orders', width: 110 }],
  rows: [{ id: 'r_1', height: 35, cells: ['East', 12] }, { id: 'r_2', height: 25, cells: ['West', 20] }],
}
const picture = { edit: 'insertPicture', upload: 'asset', x: 0, y: 0, width: 120, label: 'Photo' }
const stroke = { edit: 'drawStroke', colour: '#102040', width: 4, samples: [{ x: 0, y: 0, pressure: 1 }, { x: 20, y: 10, pressure: 0.5 }] }
const edge = { edit: 'connectFrames', from: { id: 'b_1', side: 'right' }, to: { id: 'b_2', side: 'left' }, label: 'Next' }
const boardThread = [frame, { edit: 'addComment', at: 'b_1/0.25/0.5', text: 'Draft' }]
const field = { id: 'f_1', kind: 'text', label: 'Name', required: true }
const table = { edit: 'createTable', label: 'Plan', fields: [field] }
const row = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'East' }] }
const recordThread = [table, row, { edit: 'addComment', at: 't_1/r_2', text: 'Draft' }]
const choice = { ...table, fields: [{ ...field, kind: 'choice', options: [{ id: 'o_1', label: 'Blue' }, { id: 'o_2', label: 'Gold' }], multiple: false }] }
const form = { edit: 'createForm', table: 't_1', label: 'Plan', questions: [{ field: 'f_1', required: true }] }
const twoTables = [table, { ...table, label: 'Tasks' }]
const relation = { edit: 'createRelation', sourceTable: 't_1', targetTable: 't_2', label: 'Tasks' }

it('A02 guards, saves, reopens and reverses board arrangeFrames [cap:CMD-BOARD-ARRANGE-FRAMES]', () => expect(exercise('board', 'arrangeFrames', 'editor', pair)).toBe(3))
it('A02 guards, saves, reopens and reverses board bindSheet [cap:CMD-BOARD-BIND-SHEET]', () => expect(exercise('board', 'bindSheet', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board setCalendar [cap:CMD-BOARD-SET-CALENDAR]', () => expect(exercise('board', 'setCalendar', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board addBranch [cap:CMD-BOARD-ADD-BRANCH]', () => expect(exercise('board', 'addBranch', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board moveBranch [cap:CMD-BOARD-MOVE-BRANCH]', () => expect(exercise('board', 'moveBranch', 'editor', [frame, branch, { ...branch, position: 1, label: 'Send' }], { position: 1 })).toBe(3))
it('A02 guards, saves, reopens and reverses board addComment [cap:CMD-BOARD-ADD-COMMENT]', () => expect(exercise('board', 'addComment', 'commenter', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board replyToComment [cap:CMD-BOARD-REPLY-TO-COMMENT]', () => expect(exercise('board', 'replyToComment', 'commenter', boardThread, { comment: 'm_2' })).toBe(3))
it('A02 guards, saves, reopens and reverses board editComment [cap:CMD-BOARD-EDIT-COMMENT]', () => expect(exercise('board', 'editComment', 'commenter', boardThread, { comment: 'm_2' })).toBe(3))
it('A02 guards, saves, reopens and reverses board resolveComment [cap:CMD-BOARD-RESOLVE-COMMENT]', () => expect(exercise('board', 'resolveComment', 'commenter', boardThread, { comment: 'm_2' })).toBe(3))
it('A02 guards, saves, reopens and reverses board deleteComment [cap:CMD-BOARD-DELETE-COMMENT]', () => expect(exercise('board', 'deleteComment', 'commenter', boardThread, { comment: 'm_2' })).toBe(3))
it('A02 guards, saves, reopens and reverses board bindRecords [cap:CMD-BOARD-BIND-RECORDS]', () => expect(exercise('board', 'bindRecords', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board setInkPoint [cap:CMD-BOARD-SET-INK-POINT]', () => expect(exercise('board', 'setInkPoint', 'editor', [stroke], { x: 14, y: 4, pressure: 0.25 })).toBe(3))
it('A02 guards, saves, reopens and reverses board drawStroke [cap:CMD-BOARD-DRAW-STROKE]', () => expect(exercise('board', 'drawStroke', 'editor', [])).toBe(3))
it('A02 guards, saves, reopens and reverses board resizePicture [cap:CMD-BOARD-RESIZE-PICTURE]', () => expect(exercise('board', 'resizePicture', 'editor', [picture])).toBe(3))
it('A02 guards, saves, reopens and reverses board insertPicture [cap:CMD-BOARD-INSERT-PICTURE]', () => expect(exercise('board', 'insertPicture', 'editor', [])).toBe(3))
it('A02 guards, saves, reopens and reverses board plotBoardTable [cap:CMD-BOARD-PLOT-BOARD-TABLE]', () => expect(exercise('board', 'plotBoardTable', 'editor', [frame, grid])).toBe(3))
it('A02 guards, saves, reopens and reverses board resizeBoardRow [cap:CMD-BOARD-RESIZE-BOARD-ROW]', () => expect(exercise('board', 'resizeBoardRow', 'editor', [frame, grid])).toBe(3))
it('A02 guards, saves, reopens and reverses board setBoardCell [cap:CMD-BOARD-SET-BOARD-CELL]', () => expect(exercise('board', 'setBoardCell', 'editor', [frame, grid])).toBe(3))
it('A02 guards, saves, reopens and reverses board setBoardTable [cap:CMD-BOARD-SET-BOARD-TABLE]', () => expect(exercise('board', 'setBoardTable', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board insertDiagram [cap:CMD-BOARD-INSERT-DIAGRAM]', () => expect(exercise('board', 'insertDiagram', 'editor', [])).toBe(3))
it('A02 guards, saves, reopens and reverses board importDiagram [cap:CMD-BOARD-IMPORT-DIAGRAM]', () => expect(exercise('board', 'importDiagram', 'editor', [])).toBe(3))
it('A02 guards, saves, reopens and reverses board importFlow [cap:CMD-BOARD-IMPORT-FLOW]', () => expect(exercise('board', 'importFlow', 'editor', [])).toBe(3))
it('A02 guards, saves, reopens and reverses board resizeLane [cap:CMD-BOARD-RESIZE-LANE]', () => expect(exercise('board', 'resizeLane', 'editor', pair)).toBe(3))
it('A02 guards, saves, reopens and reverses board styleFrame [cap:CMD-BOARD-STYLE-FRAME]', () => expect(exercise('board', 'styleFrame', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board hideFrame [cap:CMD-BOARD-HIDE-FRAME]', () => expect(exercise('board', 'hideFrame', 'editor', [frame])).toBe(3))
it('A02 guards, saves, reopens and reverses board stackFrame [cap:CMD-BOARD-STACK-FRAME]', () => expect(exercise('board', 'stackFrame', 'editor', pair)).toBe(3))
it('A02 guards, saves, reopens and reverses board connectFrames [cap:CMD-BOARD-CONNECT-FRAMES]', () => expect(exercise('board', 'connectFrames', 'editor', pair)).toBe(3))
it('A02 guards, saves, reopens and reverses board reconnectFrames [cap:CMD-BOARD-RECONNECT-FRAMES]', () => expect(exercise('board', 'reconnectFrames', 'editor', [...pair, edge], { id: 'e_3' })).toBe(3))
it('A02 guards, saves, reopens and reverses records addComment [cap:CMD-RECORDS-ADD-COMMENT]', () => expect(exercise('records', 'addComment', 'commenter', [table, row])).toBe(3))
it('A02 guards, saves, reopens and reverses records replyToComment [cap:CMD-RECORDS-REPLY-TO-COMMENT]', () => expect(exercise('records', 'replyToComment', 'commenter', recordThread, { comment: 'm_3' })).toBe(3))
it('A02 guards, saves, reopens and reverses records editComment [cap:CMD-RECORDS-EDIT-COMMENT]', () => expect(exercise('records', 'editComment', 'commenter', recordThread, { comment: 'm_3' })).toBe(3))
it('A02 guards, saves, reopens and reverses records resolveComment [cap:CMD-RECORDS-RESOLVE-COMMENT]', () => expect(exercise('records', 'resolveComment', 'commenter', recordThread, { comment: 'm_3' })).toBe(3))
it('A02 guards, saves, reopens and reverses records deleteComment [cap:CMD-RECORDS-DELETE-COMMENT]', () => expect(exercise('records', 'deleteComment', 'commenter', recordThread, { comment: 'm_3' })).toBe(3))
it('A02 guards, saves, reopens and reverses records moveRecord [cap:CMD-RECORDS-MOVE-RECORD]', () => expect(exercise('records', 'moveRecord', 'editor', [table, row, row])).toBe(3))
it('A02 guards, saves, reopens and reverses records collapseRecord [cap:CMD-RECORDS-COLLAPSE-RECORD]', () => expect(exercise('records', 'collapseRecord', 'editor', [table, row, row, { edit: 'moveRecord', table: 't_1', record: 'r_3', parent: 'r_2', position: 0 }])).toBe(3))
it('A02 guards, saves, reopens and reverses records renameOption [cap:CMD-RECORDS-RENAME-OPTION]', () => expect(exercise('records', 'renameOption', 'editor', [choice])).toBe(3))
it('A02 guards, saves, reopens and reverses records syncRecord [cap:CMD-RECORDS-SYNC-RECORD]', () => expect(exercise('records', 'syncRecord', 'editor', [table])).toBe(3))
it('A02 guards, saves, reopens and reverses records createForm [cap:CMD-RECORDS-CREATE-FORM]', () => expect(exercise('records', 'createForm', 'editor', [table])).toBe(3))
it('A02 guards, saves, reopens and reverses records reviseForm [cap:CMD-RECORDS-REVISE-FORM]', () => expect(exercise('records', 'reviseForm', 'editor', [table, form], { form: 'm_2' })).toBe(3))
it('A02 guards, saves, reopens and reverses records submitForm [cap:CMD-RECORDS-SUBMIT-FORM]', () => expect(exercise('records', 'submitForm', 'editor', [table, form], { form: 'm_2' })).toBe(3))
it('A02 guards, saves, reopens and reverses records createRelation [cap:CMD-RECORDS-CREATE-RELATION]', () => expect(exercise('records', 'createRelation', 'editor', twoTables)).toBe(3))
it('A02 guards, saves, reopens and reverses records setLinks [cap:CMD-RECORDS-SET-LINKS]', () => expect(exercise('records', 'setLinks', 'editor', [...twoTables, row, { ...row, table: 't_2' }, relation], { relation: 'l_5', source: 'r_3', targets: ['r_4'] })).toBe(3))
it('A02 guards, saves, reopens and reverses records setCalculations [cap:CMD-RECORDS-SET-CALCULATIONS]', () => expect(exercise('records', 'setCalculations', 'editor', [...twoTables, relation], { columns: [{ id: 'd_1', label: 'Count', kind: 'count', relation: 'l_3' }] })).toBe(3))
