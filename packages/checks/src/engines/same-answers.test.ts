import { execFile } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { describe, expect, it } from 'vitest'
import { z } from 'zod'

const Report = z.object({ engines: z.array(z.object({ engine: z.string(), answers: z.number(), differs: z.array(z.string()) })), missing: z.array(z.string()) })
describe('the same workbook in every engine', () => {
  it('N15 Chrome, the engine of Safari where the computer has it, and Node give the same answers to the last bit, and write numbers the same', async () => {
    const { stdout } = await promisify(execFile)(process.execPath, [fileURLToPath(new URL('../../run/engine-answers.mjs', import.meta.url))], { maxBuffer: 100_000_000 }), report = Report.parse(JSON.parse(stdout))
    for (const name of report.missing) process.stdout.write(`${name} is not on this computer, so it was not asked\n`)
    expect(report.engines.map(({ engine }) => engine.split(' ')[0])).toEqual(expect.arrayContaining(['Node', 'Chrome']))
    expect(report.engines.map(({ engine, differs }) => ({ engine, differs }))).toEqual(report.engines.map(({ engine }) => ({ engine, differs: [] })))
    expect(Math.min(...report.engines.map((e) => e.answers))).toBeGreaterThan(8000)
  }, 240_000)
})
