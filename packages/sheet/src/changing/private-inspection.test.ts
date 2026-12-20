import { expect, it } from 'vitest'
import { readSheet, type ReadAsk } from '../read/read-workbook.ts'
import { calculated, openSheet } from './on-the-rich-workbook.ts'

it('P11 S26 keeps plain notes out of generic objects and subsequent source traces [cap:SH-65] [cap:WORK-R2]', () => {
  const { reader } = openSheet(calculated())
  const request: ReadAsk = { role: 'editor', what: 'object', place: 'Revenue!B4', limit: 1, after: undefined }
  const trace = () => readSheet(reader, { ...request, what: 'trace' })
  const before = trace()
  expect(JSON.stringify(before)).not.toContain('Check this')
  const inspect = { ...request, includeNotes: true }
  expect(readSheet(reader, inspect)).toMatchObject({ objects: [{ cell: { value: 200, note: 'Check this' } }] })
  for (const role of ['viewer', 'commenter'] as const) expect(JSON.stringify(readSheet(reader, { ...inspect, role }))).not.toContain('Check this')
  expect(JSON.stringify(readSheet(reader, request))).not.toContain('Check this')
  expect(trace()).toEqual(before)
})
