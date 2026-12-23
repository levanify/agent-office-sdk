import { expect, it } from 'vitest'
import { z } from 'zod'
import { sessionFor } from './session.ts'

const { input, reply } = sessionFor(new Set(['deck']))
const accepts = (command: object) => input.safeParse({ id: 'f_1', changeId: 'c_1', command }).success
const opened = { id: 'f_1', session: 's_1', sequence: 1, expires: '2026-12-23T09:00:00.000Z' }
const answer = { request: 'q_1', seen: 'q_1.1', generation: 'g1' }
const reads = (body: object) => reply.safeParse({ ...opened, ...answer, ...body }).success
it('E01 T12 offers slide selections and presentations in one published session of a server with decks alone [cap:SL-51]', () => {
  const place = { selection: 'Slide 1/Title 1', baseRevision: 3 },
    session = 's_1'
  expect([
    accepts({ action: 'inspect' }),
    accepts({ action: 'join', ...place }),
    accepts({ action: 'observe', session }),
    accepts({ action: 'select', session, sequence: 1, ...place }),
    accepts({ action: 'leave', session, sequence: 2 }),
  ]).toEqual([true, true, true, true, true])
  expect([accepts({ action: 'join' }), accepts({ action: 'select', session, ...place })]).toEqual([false, false])
  const people = [{ name: 'Ann', selection: 'Slide 1' }]
  expect(reads({ status: 'selecting', revision: 3, people })).toBe(true)
  expect(reads({ status: 'selecting', people })).toBe(false)
  expect(reads({ status: 'left', revision: 3 })).toBe(true)
  expect(reads({ status: 'left', revision: 3, people })).toBe(false)
  expect(reads({ status: 'active' })).toBe(false)
  const published = z.toJSONSchema(reply)
  expect([published.type, published.anyOf]).toEqual(['object', undefined])
  expect(published).toHaveProperty(['x-forms', 'forms', 'selecting'])
})
