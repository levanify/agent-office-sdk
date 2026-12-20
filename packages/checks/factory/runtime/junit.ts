import { elementsOf, readXml, type Element } from '@office/ooxml'
import type { Ran } from '../release/standing.ts'

const source = /^(?:packages\/[\w-]+\/src|app\/src)\/(?:[\w-]+\/)*[\w.-]+\.(?:test|cases)\.tsx?$/

function counts(node: Element, total: number): void {
  const { tests, failures, errors, skipped } = node.attributes
  if (total === 0 || tests !== String(total) || failures !== '0' || skipped !== '0' || (errors ?? '0') !== '0') {
    throw new Error('Incomplete or unsuccessful test report')
  }
}

function cases(suite: Element, file: string, path: readonly string[]): readonly (readonly string[])[] {
  const names: (readonly string[])[] = []
  for (const child of elementsOf(suite)) {
    if (child.name === 'properties' && elementsOf(child).every((one) => one.name === 'property' && elementsOf(one).length === 0)) continue
    const name = child.attributes['name']
    if (name === undefined || name === '' || child.attributes['file'] !== file) throw new Error('Unidentified test in ' + file)
    if (child.name === 'testsuite') names.push(...cases(child, file, [...path, name]))
    else if (child.name === 'testcase' && elementsOf(child).length === 0) {
      names.push([...path, name])
    } else throw new Error('Unexpected test result in ' + file)
  }
  counts(suite, names.length)
  return names
}

export function successfulRun(raw: string) {
  const root = readXml(raw)
  if (root.name !== 'testsuites') throw new Error('Expected a native test report')
  const tests: Ran[] = [], inventory: Record<string, readonly (readonly string[])[]> = {}
  for (const suite of elementsOf(root)) {
    const file = suite.attributes['file']
    if (suite.name !== 'testsuite' || file === undefined || !source.test(file) || suite.attributes['name'] !== file || Object.hasOwn(inventory, file)) {
      throw new Error('Unexpected or duplicate test file')
    }
    const names = cases(suite, file, [])
    inventory[file] = names
    for (const path of names) {
      const title = path.at(-1)
      if (title === undefined) throw new Error('Expected a case title')
      tests.push({ file, title, state: 'passed' })
    }
  }
  counts(root, tests.length)
  return { tests, inventory }
}
