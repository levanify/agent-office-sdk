import { boards, type BoardEdit } from '@office/board'
import { isRefusal, refuse, type Context, type Guard, type Refusal, type SessionEvent } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { tables, type TableEdit } from '@office/table'
import { expect, it } from 'vitest'

function policy() {
  let id = 0, denied = false, calls = 0, step = ''
  const context = (): Context => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined })
  const guard: Guard = { allow: (touches, name) => {
    step = name
    expect(touches.length).toBeGreaterThan(0)
    calls++
    return denied ? refuse('not_allowed', 'Read access only') : undefined
  } }
  return { context, guard, step: () => step, deny: () => { denied = true }, grant: () => { denied = false }, calls: () => calls }
}

interface Handle {
  readonly revision: number
  readonly save: () => Uint8Array | Refusal
  readonly undo: () => SessionEvent | Refusal
  readonly redo: () => SessionEvent | Refusal
}
function bytes(handle: Handle) {
  const result = handle.save()
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function exercise(host: ReturnType<typeof policy>, session: Handle, submit: (revision: number) => SessionEvent | Refusal) {
  const before = bytes(session), revision = session.revision
  const denied = { refused: 'not_allowed', message: 'Read access only' }
  host.deny()
  expect(submit(revision)).toMatchObject(denied)
  const blocked = host.step()
  expect(session.revision).toBe(revision)
  expect(bytes(session)).toEqual(before)
  host.grant()
  expect(submit(revision)).toMatchObject({ revision: revision + 1 })
  const after = bytes(session), calls = host.calls()
  expect(after).not.toEqual(before)
  expect(submit(revision)).toMatchObject({ refused: 'changed_since' })
  expect(host.calls()).toBe(calls)
  host.deny()
  expect(session.undo()).toMatchObject(denied)
  expect(bytes(session)).toEqual(after)
  host.grant()
  expect(session.undo()).toMatchObject({ revision: revision + 2 })
  expect(bytes(session)).toEqual(before)
  host.deny()
  expect(session.redo()).toMatchObject(denied)
  expect(bytes(session)).toEqual(before)
  host.grant()
  expect(session.redo()).toMatchObject({ revision: revision + 3 })
  expect(bytes(session)).toEqual(after)
  return blocked
}

const frame = { edit: 'addFrame', label: 'A', x: 0, y: 0, width: 100, height: 100, clip: true } satisfies BoardEdit
function scene(edit: BoardEdit) {
  const host = policy(), session = boards.create('Plan', host)
  expect(session.edit([frame, { ...frame, x: 10 }])).toMatchObject({ revision: 1 })
  return exercise(host, session, revision => session.editAt(revision, [edit]))
}

const create = { edit: 'createTable', label: 'Team', fields: [{ id: 'f_1', label: 'Name', kind: 'text', required: true }] } satisfies TableEdit
const add = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'A' }] } satisfies TableEdit
function base(edit: TableEdit) {
  const host = policy(), session = tables.create('Directory', host)
  expect(session.edit([create, add])).toMatchObject({ revision: 1 })
  return exercise(host, session, revision => session.editAt(revision, [edit]))
}

it('U01 enforces host policy on creating a frame [cap:CMD-BOARD-ADD-FRAME]', () => { expect(scene(frame)).toBe('addFrame') })
it('U01 enforces host policy on moving a frame [cap:CMD-BOARD-MOVE-FRAME]', () => { expect(scene({ edit: 'moveFrame', id: 'b_1', x: 20, y: 30 })).toBe('moveFrame') })
it('U01 enforces host policy on renaming a frame [cap:CMD-BOARD-RENAME-FRAME]', () => { expect(scene({ edit: 'renameFrame', id: 'b_1', label: 'B' })).toBe('renameFrame') })
it('U01 enforces host policy on locking a frame [cap:CMD-BOARD-LOCK-FRAME]', () => { expect(scene({ edit: 'lockFrame', id: 'b_1', locked: true })).toBe('lockFrame') })
it('U01 enforces host policy on grouping a frame [cap:CMD-BOARD-REPARENT-FRAME]', () => { expect(scene({ edit: 'reparentFrame', id: 'b_2', parent: 'b_1' })).toBe('reparentFrame') })
it('U01 enforces host policy on creating a table [cap:CMD-RECORDS-CREATE-TABLE]', () => { expect(base({ ...create, label: 'Guests' })).toBe('createTable') })
it('U01 enforces host policy on adding a record [cap:CMD-RECORDS-ADD-RECORD]', () => { expect(base(add)).toBe('addRecord') })
it('U01 enforces host policy on removing a record [cap:CMD-RECORDS-DELETE-RECORD]', () => { expect(base({ edit: 'deleteRecord', table: 't_1', record: 'r_2' })).toBe('deleteRecord') })
it('U01 enforces host policy on updating a field [cap:CMD-RECORDS-SET-FIELD]', () => { expect(base({ edit: 'setField', table: 't_1', record: 'r_2', field: 'f_1', display: 'B' })).toBe('setField') })

it('U01 rolls back a denied workbook batch without publishing a revision [cap:SDK-LOCAL-BATCH] [cap:SDK-LOCAL-EVENTS]', () => {
  const guard: Guard = { allow: (_touches, _edit, index) => index === 1 ? refuse('not_allowed', 'Protected area') : undefined }
  const host = { context: shelfContext, guard }
  const session = workbooks.create('Local', host), seen: number[] = []
  session.onChange(event => { seen.push(event.revision) })
  const before = bytes(session)
  expect(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }, { edit: 'setCells', at: 'Sheet1!B1', values: [[2]] }])).toMatchObject({ refused: 'not_allowed' })
  expect(bytes(session)).toEqual(before)
  expect(session.undo()).toMatchObject({ refused: 'invalid' })
  expect(seen).toEqual([])
})

it('U01 keeps a clean workbook pristine after an invalid second address [cap:SDK-LOCAL-BATCH]', () => {
  const session = workbooks.create('Clean', { context: shelfContext })
  const before = bytes(session)
  expect(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }, { edit: 'setCells', at: 'Missing!A1', values: [[2]] }])).toHaveProperty('refused')
  expect(bytes(session)).toEqual(before)
})

it('U01 leaves no style entries behind after a rejected batch in an edited workbook [cap:SDK-LOCAL-BATCH]', () => {
  const session = workbooks.create('Edited', { context: shelfContext })
  expect(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[7]] }])).toMatchObject({ revision: 1 })
  const before = bytes(session)
  const style = { edit: 'setStyle', range: 'Sheet1!A1', font: { bold: true }, numberFormat: '0.000' } satisfies import('@office/sheet').WorkbookEdit
  expect(session.edit([style, { edit: 'setCells', at: 'Missing!A1', values: [[2]] }])).toHaveProperty('refused')
  expect(bytes(session)).toEqual(before)
  expect(session.edit([style])).toMatchObject({ revision: 2 })
  const after = bytes(session)
  expect(after).not.toEqual(before)
  const reopened = workbooks.open(after, { context: shelfContext })
  expect(bytes(reopened)).toEqual(after)
})
