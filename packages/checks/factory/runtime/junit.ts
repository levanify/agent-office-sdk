import { elementsOf, readXml, textOf, type Element } from '@office/ooxml'
import type { Ran } from '../release/standing.ts'
import type { Inventory } from './inventory.ts'

export class InvalidRun extends Error {}
const source = /^(?:packages\/[\w-]+\/src|app\/src)\/(?:[\w-]+\/)*[\w.-]+\.(?:test|cases)\.tsx?$/
export interface TestResult extends Ran { readonly suite?: readonly string[] | undefined; readonly failure?: string }

function counts(node: Element, results: readonly TestResult[]): void {
  const { tests, failures, errors, skipped } = node.attributes
  const failed = results.filter((test) => test.state === 'failed').length
  if (results.length === 0 || tests !== String(results.length) || failures !== String(failed) || skipped !== '0' || (errors ?? '0') !== '0') {
    throw new InvalidRun('Incomplete or inconsistent test report')
  }
}

function cases(suite: Element, file: string, path: readonly string[], diagnostic: boolean): readonly TestResult[] {
  const results: TestResult[] = []
  for (const child of elementsOf(suite)) {
    if (child.name === 'properties' && elementsOf(child).every((one) => one.name === 'property' && elementsOf(one).length === 0)) continue
    const name = child.attributes['name']
    if (name === undefined || name === '' || child.attributes['file'] !== file) throw new InvalidRun('Unidentified test in ' + file)
    if (child.name === 'testsuite') results.push(...cases(child, file, [...path, name], diagnostic))
    else if (child.name === 'testcase') {
      const elements = elementsOf(child), [failure] = elements
      const identity = { file, title: name, ...(path.length === 0 ? {} : { suite: path }) }
      if (elements.length === 0) results.push({ ...identity, state: 'passed' })
      else if (elements.length === 1 && failure?.name === 'failure' && (diagnostic || failure.attributes['type'] === 'AssertionError') && elementsOf(failure).length === 0) {
        const kind = failure.attributes['type'], message = failure.attributes['message'] ?? ''
        const reason = kind === 'AssertionError' ? textOf(failure) : 'Error: ' + message
        results.push({ ...identity, state: 'failed', failure: reason })
      } else throw new InvalidRun('Unexpected test result in ' + file)
    } else throw new InvalidRun('Unexpected test entry in ' + file)
  }
  counts(suite, results)
  return results
}

export function inventoryOf(results: readonly TestResult[]): Inventory {
  const names: Record<string, string[][]> = {}
  for (const { file, suite, title } of results) {
    if (!source.test(file)) throw new InvalidRun('Unexpected file in test inventory')
    const paths = names[file] ?? []
    paths.push([...suite ?? [], title])
    names[file] = paths
  }
  return names
}

export function nativeResults(raw: string, diagnostic = false) {
  const root = readXml(raw)
  if (root.name !== 'testsuites') throw new InvalidRun('Expected a native test report')
  const details: TestResult[] = [], seen = new Set<string>()
  for (const suite of elementsOf(root)) {
    const file = suite.attributes['file']
    if (suite.name !== 'testsuite' || file === undefined || !source.test(file) || suite.attributes['name'] !== file || seen.has(file)) {
      throw new InvalidRun('Unexpected or duplicate test file')
    }
    seen.add(file)
    details.push(...cases(suite, file, [], diagnostic))
  }
  counts(root, details)
  const tests = details.map(({ file, title, state }) => ({ file, title, state }))
  return { tests, details, inventory: inventoryOf(details) }
}

export function successfulRun(raw: string) {
  const result = nativeResults(raw)
  if (result.tests.some((one) => one.state !== 'passed')) throw new InvalidRun('The test run failed')
  return result
}
