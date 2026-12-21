import { isRefusal, type Refusal } from '@office/core'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { expect, test } from 'vitest'
import { tables, type Recurrence } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const rule = { version: 1, artifact: 'a_1', table: 't_1', workflow: 'daily', zone: 'Test/Season', time: '02:30',
  first: '2024-03-09', every: 'daily', catchUp: 'all' } satisfies Recurrence
const access = () => ({ artifact: 'a_1', table: 't_1', workflow: 'daily', subject: 'u_1', role: 'editor' })
function instant(zone: string, day: string, time: string) {
  expect(zone).toBe('Test/Season')
  expect(time).toBe('02:30')
  if (day === '2024-03-10') return []
  if (day === '2024-11-03') return [day + 'T07:30:00Z', day + 'T06:30:00Z']
  return [day + (day > '2024-03-10' && day < '2024-11-03' ? 'T06:30:00Z' : 'T07:30:00Z')]
}

test('A07 skips the missing hour and recovers the same unconfirmed occurrence after restart [cap:RT-57]', () => {
  expect(tables.recurrence).toBeTypeOf('function')
  const cursor = value(tables.recurrence(rule, access, instant))
  const first = value(cursor.poll('2024-03-12T10:00:00Z'))
  if (first === null) throw new Error('Missing occurrence')
  expect(first).toMatchObject({ day: '2024-03-09', at: '2024-03-09T07:30:00Z' })
  const copy = value(tables.openRecurrence(value(cursor.save()), access, instant))
  expect(copy.poll('2024-03-15T12:00:00Z')).toEqual(first)
  expect(copy.confirm(first.key)).toBe(true)
  expect(copy.poll('2024-03-11T06:29:59Z')).toBeNull()
  const second = value(copy.poll('2024-03-11T06:30:00Z'))
  if (second === null) throw new Error('Missing successor')
  expect(second).toMatchObject({ day: '2024-03-11', at: '2024-03-11T06:30:00Z' })
  expect(copy.confirm(first.key)).toBe(true)
  expect(copy.poll('2024-03-11T06:30:00Z')).toEqual(second)
  expect(copy.confirm(second.key)).toBe(true)
  expect(copy.poll('2024-03-11T23:59:59Z')).toBeNull()
})

test('A02 coalesces a backlog and emits the earlier repeated instant just once [cap:RT-57]', () => {
  expect(tables.openRecurrence).toBeTypeOf('function')
  const cursor = value(tables.recurrence({ ...rule, catchUp: 'latest', first: '2024-11-01' }, access, instant))
  const latest = value(cursor.poll('2024-11-03T06:45:00Z'))
  if (latest === null) throw new Error('Missing occurrence')
  expect(latest).toMatchObject({ day: '2024-11-03', at: '2024-11-03T06:30:00Z' })
  expect(cursor.confirm('wrong')).toMatchObject({ refused: 'changed_since' })
  value(cursor.confirm(latest.key))
  const saved = value(cursor.save())
  const copy = value(tables.openRecurrence(saved, access, instant))
  expect(copy.save()).toEqual(saved)
  expect(copy.poll('2024-11-03T07:45:00Z')).toBeNull()
  expect(copy.poll('2024-11-04T07:30:00Z')).toMatchObject({ day: '2024-11-04' })
})

test('A06 rechecks the scheduled workflow grant before acknowledging or revealing a pending run [cap:RT-57]', () => {
  expect(tables.recurrence).toBeTypeOf('function')
  let grant = access()
  const cursor = value(tables.recurrence({ ...rule, every: 'weekly' }, () => grant, instant))
  const first = value(cursor.poll('2024-03-09T10:00:00Z'))
  if (first === null) throw new Error('Missing occurrence')
  const saved = value(cursor.save())
  for (grant of [{ ...access(), workflow: 'other' }, { ...access(), table: 't_2' }, { ...access(), role: 'viewer' }, { ...access(), subject: 'u_2' }]) {
    expect(cursor.confirm(first.key)).toMatchObject({ refused: 'not_allowed' })
    expect(cursor.poll('2024-03-16T10:00:00Z')).toMatchObject({ refused: 'not_allowed' })
    expect(tables.openRecurrence(saved, () => grant, instant)).toMatchObject({ refused: 'not_allowed' })
  }
  grant = access()
  expect(cursor.save()).toEqual(saved)
  value(cursor.confirm(first.key))
  expect(cursor.poll('2024-03-16T10:00:00Z')).toMatchObject({ day: '2024-03-16', at: '2024-03-16T06:30:00Z' })
})

test('F03 rejects damaged dates, impossible timezone mappings and substituted cursor keys [cap:RT-57]', () => {
  expect(tables.recurrence).toBeTypeOf('function')
  expect(tables.recurrence({ ...rule, first: '2024-02-30' }, access, instant)).toMatchObject({ refused: 'invalid' })
  const bad = value(tables.recurrence(rule, access, () => ['2025-01-01T00:00:00Z']))
  expect(bad.poll('2024-03-09T10:00:00Z')).toMatchObject({ refused: 'invalid' })
  const cursor = value(tables.recurrence(rule, access, instant))
  const first = value(cursor.poll('2024-03-09T10:00:00Z'))
  if (first === null) throw new Error('Missing occurrence')
  const saved = value(cursor.save())
  const broken = bytesOfText(textOfBytes(saved).replace(first.key, 'changed'))
  for (const bytes of [broken, saved.slice(1), new Uint8Array([255])]) {
    expect(tables.openRecurrence(bytes, access, instant)).toMatchObject({ refused: 'invalid' })
  }
})
