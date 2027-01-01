import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { productOf, testState, pageData } from '../../factory/reports/feature-catalogue.ts'

it('M04 maps all four roadmap product codes and related commands without mixing Office companions and slides', () => {
  expect(['SH-01', 'DO-01', 'SL-01', 'PD-01'].map((id) => productOf(id, 'Benchmark'))).toEqual([
    'Sheets',
    'Docs',
    'Decks',
    'PDF',
  ])
  expect(productOf('CMD-DECK-UPDATE-LINKS', 'Command')).toBe('Decks')
  expect(productOf('FN-ABS', 'Formula')).toBe('Sheets')
  expect(productOf('POWERPOINT-INSPECT', 'Office')).toBe('Office add-ins')
})
it('M04 never counts absent, failed, stale or mixed test evidence as verified', () => {
  expect(testState(2, undefined)).toBe('Not run')
  expect(testState(0, [])).toBe('No case')
  expect(testState(2, ['passed'])).toBe('Incomplete')
  expect(testState(2, ['passed', 'did not run'])).toBe('Incomplete')
  expect(testState(2, ['failed', 'passed'])).toBe('Failed')
  expect(testState(2, ['passed', 'passed'])).toBe('Passed')
})
it('M04 keeps script-like titles as ordinary searchable text on disk', () => {
  const title = '</script><script>value & more</script>'
  const encoded = pageData([title])
  expect(encoded).not.toContain('<')
  expect(Schema.decodeUnknownSync(Schema.Array(Schema.String))(JSON.parse(encoded))).toEqual([title])
})
