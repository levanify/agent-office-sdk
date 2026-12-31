import { afterEach, expect, it, vi } from 'vitest'
import { SmallOffice } from '../connection/small-office-cases.ts'
import { openersFor } from './openers.ts'

afterEach(() => {
  vi.unstubAllGlobals()
})
it('U07 keeps the default Office connection limited to Office editors [cap:WORK-K2] [cap:WORK-K3]', () => {
  const { office, connection } = new SmallOffice()
  const openers = openersFor(connection.wire)
  expect(Object.keys(openers).sort()).toEqual(['deck', 'document', 'spreadsheet'])
  const joined = () =>
    office.join(() => {
      throw new Error('Opening the same workspace created another connection')
    })
  const first = joined()
  expect(joined()).toBe(first)
  expect(first.toApprove).toBe(connection.toApprove)
})
