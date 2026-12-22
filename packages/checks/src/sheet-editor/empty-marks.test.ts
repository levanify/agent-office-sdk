import { execFile } from 'node:child_process'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'

it('R03 skips empty cell indicators on scroll and paints a remote note until removal [cap:GATE-530]', async () => {
  const script = `
import { servePage } from './packages/checks/run/sheet-editor-page.mjs'
const served = await servePage({
  file: 'sheet-marks.ts',
  from: 'new Map<string, Note>()',
  to: 'new class extends Map<string, Note> { override has(key: string) { performance.mark("note-query"); return super.has(key) } }()'
})
try {
  const { page, errors } = await served.open('busy', { width: 1440, height: 900 })
  const result = await page.evaluate(async () => {
    const grid = document.querySelector('.ao-grid-scroll')
    const image = () => document.querySelector('.ao-grid-picture').toDataURL()
    const settle = async () => {
      for (let i = 0; i < 6; i++) await new Promise(requestAnimationFrame)
    }
    const observe = async text => {
      grid.scrollTop = 0
      if (text !== undefined) globalThis.host.other([{ edit: 'setNote', cell: 'Sheet1!B12', text }])
      await settle()
      const start = image()
      performance.clearMarks('note-query')
      grid.scrollTop = 100
      await settle()
      const end = image()
      if (start === end) throw Error('Scroll did not redraw the grid')
      return { end, reads: performance.getEntriesByName('note-query').length }
    }
    const before = await observe()
    const during = await observe('Filing')
    const after = await observe(null)
    return [before.end !== during.end, during.reads > 0, before.end === after.end, before.reads, after.reads]
  })
  console.log(...result, errors.length)
} finally {
  await served.close()
}
`
  const { stdout } = await promisify(execFile)(process.execPath, ['--no-env-file', '--no-install', '--eval', script], {
    cwd: new URL('../../../../', import.meta.url),
  })
  const [changed, queried, restored, before, after, errors] = stdout.trim().split(' ')
  expect(errors).toBe('0')
  expect([changed, queried, restored]).toEqual(['true', 'true', 'true'])
  expect(Number(before) + Number(after)).toBe(0)
}, 120_000)
