import { expect, it } from 'vitest'
import { said } from './values.ts'

const value = (number: number): unknown => { const read = said(number, false); return 'kind' in read && read.kind === 'value' ? read.value : undefined }
it('S01 a whole number from an agent keeps 15 digits, as when a person types it', () => {
  expect([1_234_567_890_123_456, -1_234_567_890_123_456, 123_456_789_012_345, 1e21, 0].map(value)).toEqual([1_234_567_890_123_450, -1_234_567_890_123_450, 123_456_789_012_345, 1e21, 0])
})
it('S01 a worked out fraction from an agent keeps everything it has', () => {
  expect([0.799_999_999_999_999_9, 0.1 + 0.2, 1 / 3].map(value)).toEqual([0.799_999_999_999_999_9, 0.1 + 0.2, 1 / 3])
})
it('S01 a long number sent as text keeps every digit', () => {
  expect(said({ kind: 'text', text: '1234567890123456' }, false)).toEqual({ kind: 'value', value: '1234567890123456' })
})
