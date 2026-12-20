import { isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { board, boards, scene, type BoardEdit } from '../public.ts'

function host() {
  let next = 0
  return { context: () => ({ ids: { next: () => String(++next) }, author: 'u_1', linked: () => undefined, upload: () => undefined, now: '2026-01-01T00:00:00Z' }) }
}
function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const frame = { edit: 'addFrame', label: 'Tasks', x: 30, y: 20, width: 200, height: 100, clip: true } satisfies BoardEdit
const binding = { source: 'a_A', table: 't_1', fields: ['f_3', 'f_1'], group: 'f_1', order: 'f_2', measure: 'f_3' }
const bind = { edit: 'bindRecords', id: 'b_1', binding } satisfies BoardEdit
function sample() {
  expect(board.listed('bindRecords')?.role).toBe('editor')
  const session = boards.create('Plan', host())
  value(session.edit([frame, { ...frame, x: 1, label: 'Note, "A"\n李' }]))
  return session
}

function open() {
  const session = sample()
  value(session.edit([bind]))
  let role: Role | undefined = 'viewer', allowed = true, writable = true, status = 'o_1'
  const moves: string[][] = []
  const child = {
    cards: (table: string, columns: { readonly fields: readonly string[] }) => {
      expect(table).toBe(binding.table)
      expect(columns.fields).toEqual(binding.fields)
      return {
        revision: 5, groups: [{ key: status, count: 1, seconds: 90, ids: ['r_1'] }],
        rows: [{ id: 'r_1', cells: [
          { field: 'f_3', kind: 'duration', value: 90, display: '00:01:30' },
          { field: 'f_1', kind: 'choice', value: status, display: 'Hello,\r\n"team"' },
        ] }],
      }
    },
    kanban: (table: string, group: string, order: string) => ({
      move: (revision: number, id: string, target: string | null, position: number) => {
        if (!writable || target === null) return refuse('not_allowed', 'Read only')
        moves.push([table, group, order, String(revision), id, target, String(position)])
        status = target
        return undefined
      },
    }),
  }
  const view = boards.embedded(session, () => role, id => allowed && id === 'a_A' ? child : undefined)
  return { session, view, moves, set: (next?: Role, read = true, write = true) => { role = next; allowed = read; writable = write } }
}

test('A01 binds and unbinds an embedded source independently of its contents [cap:BO-21]', () => {
  const session = sample()
  const before = session.save()
  value(session.edit([bind]))
  const bytes = value(session.save())
  expect(scene(value(boards.open(bytes, host())).reader).at(0)?.binding).toEqual(binding)
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(bytes)
  value(session.edit([{ ...bind, binding: null }]))
  expect(session.save()).toEqual(before)
})

test('A09 refuses duplicate projections and malformed persisted source IDs [cap:BO-21]', () => {
  const session = sample()
  const prior = session.save()
  expect(session.edit([{ ...bind, binding: { ...binding, fields: ['f_1', 'f_1'] } }])).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(prior)
  value(session.edit([bind]))
  const damaged = textOfBytes(value(session.save())).replace('a_A', 'wrong')
  expect(boards.open(bytesOfText(damaged), host())).toMatchObject({ refused: 'invalid' })
})

test('A06 intersects board and child permission on every card action [cap:BO-18] [cap:BO-28]', () => {
  const { session, view, moves, set } = open()
  const move = () => view.move('b_1', 2, 5, 'r_1', 'o_2', 0)
  const saved = value(session.save())
  const readers: readonly Role[] = ['viewer', 'commenter']
  for (const role of readers) {
    set(role)
    expect(value(view.read('b_1')).groups.at(0)?.key).toBe('o_1')
    expect(move()).toMatchObject({ refused: 'not_allowed' })
  }
  set('owner', true, false)
  expect(move()).toMatchObject({ refused: 'not_allowed' })
  set('editor')
  value(move())
  expect(moves).toEqual([['t_1', 'f_1', 'f_2', '5', 'r_1', 'o_2', '0']])
  expect(value(view.read('b_1')).groups.at(0)?.key).toBe('o_2')
  expect(session.save()).toEqual(saved)
  expect(textOfBytes(saved)).not.toContain('team')
  set('editor', false)
  expect(view.read('b_1')).toMatchObject({ refused: 'not_allowed' })
  set()
  expect(view.read('b_1')).toMatchObject({ refused: 'not_allowed' })
})

test('E03 checks frame revision, ancestor lock and hidden state before dispatch [cap:BO-18] [cap:BO-28]', () => {
  const { session, view, moves, set } = open()
  set('editor')
  value(session.edit([{ edit: 'reparentFrame', id: 'b_1', parent: 'b_2' }]))
  expect(view.move('b_1', 2, 5, 'r_1', 'o_2', 0)).toMatchObject({ refused: 'changed_since' })
  value(session.edit([{ edit: 'lockFrame', id: 'b_2', locked: true }]))
  expect(view.move('b_1', 4, 5, 'r_1', 'o_2', 0)).toMatchObject({ refused: 'locked' })
  expect(session.edit([{ ...bind, binding: null }])).toMatchObject({ refused: 'locked' })
  value(session.undo())
  value(session.edit([{ edit: 'hideFrame', id: 'b_2', hidden: true }]))
  expect(view.read('b_1')).toMatchObject({ refused: 'not_allowed' })
  expect(moves).toEqual([])
})

function rows(csv: string) {
  const output: string[][] = []
  let line: string[] = [], cell = '', quoted = false
  for (let i = 0; i < csv.length; i++) {
    const c = csv.charAt(i)
    if (c === '"') {
      if (quoted && csv.charAt(i + 1) === '"') {
        cell += '"'
        i++
      } else quoted = !quoted
    } else if (!quoted && (c === ',' || c === '\r')) {
      line.push(cell)
      cell = ''
      if (c === '\r') {
        expect(csv.charAt(++i)).toBe('\n')
        output.push(line)
        line = []
      }
    } else cell += c
  }
  expect([cell, line, quoted]).toEqual(['', [], false])
  return output
}

test('F09 exports selected labels and authorized cells in spatial and column order [cap:BO-51]', () => {
  const { view, set } = open()
  const csv = () => view.csv(['b_1', 'b_2'])
  expect(rows(textOfBytes(value(csv())))).toEqual([
    ['frame', 'record', 'field', 'text'], ['b_2', '', '', 'Note, "A"\n李'], ['b_1', '', '', 'Tasks'],
    ['b_1', 'r_1', 'f_3', '00:01:30'], ['b_1', 'r_1', 'f_1', 'Hello,\r\n"team"'],
  ])
  expect(view.csv(['b_2', 'b_2'])).toMatchObject({ refused: 'invalid' })
  set('viewer', false)
  expect(csv()).toMatchObject({ refused: 'not_allowed' })
})
