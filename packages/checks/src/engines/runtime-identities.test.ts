import { expect, it } from 'vitest'
import { compareAnswers } from './engine-comparison.ts'

const values = Array.from({ length: 8001 }, (_, index) => String(index))
const browsers = {
  'Bun 1.5.0': values,
  'Chrome 159.0.8154.113': values,
  'Firefox 162.0.1': values,
  'Safari 27.2': values,
}
const all = { ...browsers, 'Node 22.23.4': values, 'JavaScriptCore 21624.5.1.11.3': values }
it('N15 distinguishes browser qualification from the original Node comparison [cap:GATE-532]', () => {
  const standard = ['Bun', 'Chrome', 'Firefox', 'Safari']
  expect(compareAnswers(browsers, [])).toMatchObject({
    missing: ['Node'],
    qualified: true,
    qualificationTargets: standard,
    originalQualified: false,
  })
  expect(compareAnswers(browsers, ['Node'])).toMatchObject({
    missing: ['Node'],
    qualified: false,
    qualificationTargets: [...standard, 'Node'],
    originalQualified: false,
  })
  expect(compareAnswers(all, [])).toMatchObject({ missing: [], qualified: true, originalQualified: true })
  expect(compareAnswers(all, ['Node'])).toMatchObject({ missing: [], qualified: true, originalQualified: true })
  const different = { ...all, 'Node 22.23.4': values.with(8000, 'different') }
  expect(compareAnswers(different, [])).toMatchObject({
    missing: [],
    matched: false,
    qualified: false,
    originalQualified: false,
  })
})
it('N15 rejects blank, absent and substituted runtime versions in otherwise complete comparisons [cap:GATE-532]', () => {
  for (const [label, invalid] of [
    ['Safari 27.2', 'Safari '],
    ['Firefox 162.0.1', 'Firefox undefined'],
    ['Chrome 159.0.8154.113', 'Chrome'],
    ['Node 22.23.4', 'Node Bun 1.5.0'],
    ['Bun 1.5.0', 'Bun unknown'],
  ] as const) {
    const observations = Object.fromEntries(
      Object.entries(all).map(([key, lines]) => [key === label ? invalid : key, lines]),
    )
    const report = compareAnswers(observations, ['Node'])
    expect(report.missing, invalid).toEqual([label.split(' ')[0]])
    expect(report.qualified, invalid).toBe(false)
  }
})
