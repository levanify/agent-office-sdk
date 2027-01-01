import { expect, it } from 'vitest'
import { readRun } from '../../factory/expanded/verify.ts'
import { ourRepository } from './small-repository.ts'

const file = 'packages/core/src/changes/local-copy.test.ts'
const title = 'C01 repeats & reopens “α”'
const suite = (count: number, body: string) =>
  `<testsuites tests="${count}" skipped="0" failures="0"><testsuite name="${file}" file="${file}" tests="${count}" failures="0" skipped="0"><properties><property name="GIT_AUTHOR_NAME" value="private"/></properties><testsuite file="${file}" name="changes" tests="${count}" skipped="0" failures="0">${body}</testsuite></testsuite></testsuites>`
const entry = `<testcase name="C01 repeats &amp; reopens “α”" file="${file}"/>`

it('M04 retains repeated nested cases in a run without exposing host properties', () => {
  const result = readRun(ourRepository, suite(2, entry + entry))
  expect(result).toEqual([
    { file, title, state: 'passed' },
    { file, title, state: 'passed' },
  ])
})

it('M04 rejects partial, contradictory, skipped and retried native test reports', () => {
  for (const report of [
    suite(0, ''),
    suite(2, entry),
    suite(1, entry).slice(0, -5),
    suite(1, entry.replace(file, '../outside.test.ts')),
    suite(1, entry).replaceAll(file, '../outside.test.ts'),
    suite(1, entry).replace('failures="0"', 'failures="1"'),
    suite(1, entry).replace('skipped="0"', 'skipped="1"'),
    ...['failure', 'error', 'skipped', 'flakyFailure', 'rerunFailure'].map((reason) =>
      suite(1, entry.replace('/>', `><${reason}/></testcase>`)),
    ),
  ])
    expect(() => readRun(ourRepository, report)).toThrow()
})

it('M04 compares the full ordered suite path and preserves required duplicate counts', async () => {
  const { missingCases } = await import('../../factory/runtime/inventory.ts')
  const expected = {
    [file]: [
      ['one', title],
      ['one', title],
      ['two', title],
    ],
  }
  const other = { [file]: [['one', title], ['two', title], ['two', title], ['extra']] }
  expect(missingCases(expected, other)).toEqual([[file, 'one', title]])
  expect(missingCases(expected, { [file]: [['extra'], ['two', title], ['one', title], ['one', title]] })).toEqual([])
  expect(missingCases(expected, {})).toHaveLength(3)
})

it('M04 records real assertion failures without accepting them as a clean run or accepting a broken loader', async () => {
  const { nativeResults } = await import('../../factory/runtime/junit.ts')
  const failure = entry.replace('/>', '><failure type="AssertionError">AssertionError: expected 2</failure></testcase>')
  const xml = suite(2, entry + failure).replaceAll('failures="0"', 'failures="1"')
  expect(nativeResults(xml).tests).toEqual([
    { file, title, state: 'passed' },
    { file, title, state: 'failed' },
  ])
  expect(() => readRun(ourRepository, xml)).toThrow()
  expect(() => nativeResults(xml.replace('AssertionError', 'SyntaxError'))).toThrow()
  expect(() => nativeResults(xml.replace('failures="1"', 'failures="0"'))).toThrow()
})
