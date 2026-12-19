import { describe, expect, it } from 'vitest'
import { fileURLToPath } from 'node:url'
import { spawnSync } from 'node:child_process'

const script = fileURLToPath(new URL('../../run/sheet-editor-speed.mjs', import.meta.url))
const measured = (group: string): { readonly code: number | null; readonly wrong: readonly string[] } => {
  const { status, stdout, stderr } = spawnSync(process.execPath, [script, group], { encoding: 'utf8' })
  process.stdout.write(stdout)
  return { code: status, wrong: [...stdout.split('\n').filter((line) => /PROBLEM|not decided {2}/.test(line)), stderr.trim()].filter((line) => line !== '') }
}
describe('how quick the spreadsheet editor is, in Chrome', () => {
  it('R03 misses no picture while it scrolls 100,000 cells with rules and charts, and a few for each change by others when the processor is four times slower', () => {
    expect(measured('scroll')).toEqual({ code: 0, wrong: [] })
  }, 240_000)
  it('R04 shows each of 20 letters within 50 milliseconds in 100,000 cells, and Enter within 100', () => {
    expect(measured('letters')).toEqual({ code: 0, wrong: [] })
  }, 240_000)
  it('F01 opens each of the largest models within five seconds', () => {
    expect(measured('opening')).toEqual({ code: 0, wrong: [] })
  }, 600_000)
  it('R08 notices a version that is a little slower, or slower only with charts, names the function, and does not blame the same version', () => {
    expect(measured('slower')).toEqual({ code: 0, wrong: [] })
  }, 600_000)
})
