import { writeFileSync } from 'node:fs'
import type { Reporter, TestCase, TestModule, TestSuite, Vitest } from 'vitest/node'

interface Counted {
  readonly text: string
  readonly tests: number
  readonly failures: number
  readonly skipped: number
}
const signs: Readonly<Record<string, string>> = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  '\n': '&#10;',
  '\r': '&#13;',
  '\t': '&#9;',
}
const notInXml = /[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu
const escaped = (text: string): string =>
  text.replaceAll(notInXml, '\uFFFD').replaceAll(/[&<>"\n\r\t]/g, (sign) => signs[sign] ?? sign)
const withAttributes = (values: Readonly<Record<string, string | number>>): string =>
  Object.entries(values)
    .map(([name, value]) => ` ${name}="${escaped(String(value))}"`)
    .join('')
function entry(
  file: string,
  name: string,
  state: string,
  error?: Readonly<{ name?: string; message: string; stack?: string }>,
): Counted {
  const failed = state === 'failed',
    { name: type = 'Error', message = 'It failed', stack = '' } = error ?? {},
    why = failed
      ? `<failure${withAttributes({ type, message })}>${escaped(`${type}: ${message}\n${stack}`)}</failure>`
      : state === 'passed'
        ? ''
        : '<skipped/>'
  return {
    text: `<testcase${withAttributes({ name, file })}>${why}</testcase>`,
    tests: 1,
    failures: failed ? 1 : 0,
    skipped: failed || state === 'passed' ? 0 : 1,
  }
}
function together(tag: string, named: Readonly<Record<string, string>>, parts: readonly Counted[]): Counted {
  const sum = (of: 'tests' | 'failures' | 'skipped'): number => parts.reduce((total, part) => total + part[of], 0),
    counts = { tests: sum('tests'), failures: sum('failures'), skipped: sum('skipped') }
  return {
    ...counts,
    text: `<${tag}${withAttributes({ ...named, ...counts })}>${parts.map(({ text }) => text).join('')}</${tag}>`,
  }
}
const broken = '(unhandled error)'
function partsOf(file: string, suite: TestModule | TestSuite): readonly Counted[] {
  const own = suite.errors().map((error) => entry(file, broken, 'failed', error)),
    inside = [...suite.children].map((one: TestCase | TestSuite) => {
      if (one.type === 'suite') return together('testsuite', { name: one.name, file }, partsOf(file, one))
      const { state, errors } = one.result()
      return entry(file, one.name, state, errors?.[0])
    })
  return [...own, ...inside]
}

export default class Report implements Reporter {
  #output = ''
  onInit({ config }: Vitest): void {
    if (typeof config.outputFile !== 'string') throw new Error('Say where the report goes with --outputFile')
    this.#output = config.outputFile
  }
  onTestRunEnd(modules: readonly TestModule[]): void {
    const files = modules.map((one) =>
      together(
        'testsuite',
        { name: one.relativeModuleId, file: one.relativeModuleId },
        partsOf(one.relativeModuleId, one),
      ),
    )
    writeFileSync(this.#output, `<?xml version="1.0" encoding="UTF-8"?>\n${together('testsuites', {}, files).text}\n`)
  }
}
