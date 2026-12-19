import { expect, it } from 'vitest'
import { groupedDate } from './pivot-report.ts'

it('S11 N05 uses the workbook date system for grouping dates, retaining blanks and rejecting invalid dates', () => {
  expect(groupedDate(0, 'quarter', true)).toBe('1904 Q1')
  expect(groupedDate(60, 'month', false)).toBe('1900-02')
  expect(groupedDate(45292.75, 'month', false)).toBe('2024-01')
  expect(groupedDate(43830.75, 'month', true)).toBe('2024-01')
  expect(groupedDate(null, 'quarter', false)).toBeNull()
  expect(groupedDate(2_958_466, 'year', false)).toBeUndefined()
  expect(groupedDate(2_958_465, 'year', true)).toBeUndefined()
  expect(groupedDate('2024', 'year', true)).toBeUndefined()
})
