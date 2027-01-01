import { Result } from 'effect'
import { readAs, sessionFor } from '@office/core'
import { expect, it } from 'vitest'
import { listedPeople } from './listed-people.ts'

it('C09 lists at most 500 people beside a shared selection and counts the others [cap:GATE-527] [cap:SH-63]', () => {
  const crowd = (count: number) => Array.from({ length: count }, (_, n) => ({ name: 'Person ' + n }))
  const reply = { id: 'a_1', session: 's_1', sequence: 1, expires: 'soon', status: 'selecting', revision: 1 }
  const answer = { request: 'q_1', seen: 'q_1.1', generation: 'g1' }
  const accepts = (fields: object): boolean =>
    Result.isSuccess(readAs(sessionFor(new Set(['spreadsheet'])).reply, { ...reply, ...answer, ...fields }))
  expect(listedPeople(crowd(2))).toEqual({ people: crowd(2) })
  expect(listedPeople(crowd(500))).toEqual({ people: crowd(500) })
  expect(listedPeople(crowd(503))).toEqual({ people: crowd(500), others: 3 })
  for (const count of [0, 500, 503]) expect(accepts(listedPeople(crowd(count)))).toBe(true)
  expect(accepts({ people: crowd(501) })).toBe(false)
})
