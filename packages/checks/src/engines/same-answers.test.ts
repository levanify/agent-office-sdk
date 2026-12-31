import { execFile } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { compareAnswers } from './engine-comparison.ts'

const Report = Schema.Struct({
  first: Schema.String,
  engines: Schema.Array(
    Schema.Struct({
      engine: Schema.String,
      answers: Schema.Finite,
      differs: Schema.Array(Schema.String),
      print: Schema.String,
    }),
  ),
  missing: Schema.Array(Schema.String),
})

describe('the same workbook in every engine', () => {
  let report: typeof Report.Type
  beforeAll(async () => {
    const { stdout } = await promisify(execFile)(
      process.execPath,
      [
        '--no-env-file',
        '--no-install',
        fileURLToPath(new URL('../../run/engine-answers.mjs', import.meta.url)),
        '--available',
      ],
      { maxBuffer: 100_000_000 },
    )
    report = Schema.decodeUnknownSync(Report)(JSON.parse(stdout))
    process.stdout.write(stdout)
  }, 240_000)
  it('N15 Chrome, the engine of Safari where the computer has it, and Node give the same answers to the last bit, and write numbers the same', () => {
    expect(report.engines.map(({ engine }) => engine.split(' ')[0])).toEqual(expect.arrayContaining(['Bun', 'Chrome']))
    expect(report.engines.map(({ engine, differs }) => ({ engine, differs }))).toEqual(
      report.engines.map(({ engine }) => ({ engine, differs: [] })),
    )
    expect(Math.min(...report.engines.map((e) => e.answers))).toBeGreaterThan(8000)
  })
  it('N15 identifies the real server and compares the complete browser answer sequence [cap:GATE-532]', () => {
    expect(report.first).toBe(`Bun ${Bun.version}`)
    expect(new Set(report.engines.map((e) => e.answers)).size).toBe(1)
    expect(new Set(report.engines.map((e) => e.print)).size).toBe(1)
    for (const { print } of report.engines) expect(print).toMatch(/^[a-f0-9]{64}$/)
    const names = report.engines.map((e) => e.engine.split(' ')[0])
    for (const target of ['Safari', 'Firefox', 'Node'])
      expect(report.missing.includes(target)).toBe(!names.includes(target))
    if (process.env['N15_NODE'] === undefined) expect(names).not.toContain('Node')
    if (process.env['N15_SAFARI_PORT'] === undefined) expect(names).not.toContain('Safari')
  })
})
it('N15 refuses partial comparisons even when only a trailing answer is missing [cap:GATE-532]', () => {
  const rows = Array.from({ length: 8002 }, (_, i) => 'value ' + String(i))
  const found = { 'Bun 1.5.0': rows, 'Chrome 152': rows, 'JavaScriptCore 215': rows }
  expect(compareAnswers(found, [])).toMatchObject({ missing: ['Firefox', 'Safari', 'Node'], qualified: false })
  const full = { ...found, 'Firefox 150': rows, 'Safari 26': rows }
  expect(compareAnswers(full, [])).toMatchObject({ missing: ['Node'], qualified: true })
  expect(compareAnswers(full, ['Node'])).toMatchObject({ missing: ['Node'], qualified: false })
  const all = { ...full, 'Node 22': rows }
  expect(compareAnswers(all, ['Node'])).toMatchObject({ missing: [], qualified: true })
  for (const altered of [rows.slice(0, -1), [...rows, 'extra'], rows.with(17, 'different')]) {
    const report = compareAnswers({ ...all, 'Chrome 152': altered }, [])
    expect(report.engines.find((e) => e.engine === 'Chrome 152')?.differs).toHaveLength(1)
    expect(report).toMatchObject({ qualified: false })
  }
  expect(compareAnswers({ 'Bun 1.5.0': rows.slice(0, 8000), 'Chrome 152': rows.slice(0, 8000) }, [])).toMatchObject({
    matched: false,
  })
})
