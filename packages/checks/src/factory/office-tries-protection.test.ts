import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { workbooks } from '@office/sheet'
import type { Desk } from '../../factory/native/drive.ts'
import { byOffice, same } from '../../factory/native/judge.ts'
import { scriptFor } from '../../factory/native/scripts.ts'
import { captureAll } from '../../factory/native/session.ts'
import { good, host, type Specimen } from '../../factory/native/specimen.ts'
import { specimens } from '../../factory/native/specimens.ts'
import { Store } from '../../factory/native/store.ts'
import { expect, it } from 'vitest'

function named(name: string): Specimen {
  const found = specimens.find((one) => one.name === name)
  if (found === undefined) throw new Error('No specimen is called ' + name)
  return found
}
const savedAgain = (bytes: Uint8Array): Uint8Array =>
  good(good(workbooks.importOffice(bytes, 'Saved.xlsx', host())).exportOffice()).bytes
async function mismatches(specimen: Specimen, answers: Readonly<Record<string, boolean>>) {
  const folder = mkdtempSync(join(tmpdir(), 'protection-'))
  let given: readonly string[] = []
  try {
    const store = new Store(folder),
      desk: Desk = {
        windows: () => [],
        openNames: () => [],
        start: (_program, papers, asked) => {
          expect(asked.triesProtection).toBe(true)
          given = asked.shown
          writeFileSync(papers.saved, savedAgain(new Uint8Array(readFileSync(papers.source))))
          const said = Object.entries({ 'opened as': 'it', ...answers }).map(([key, answer]) => key + '\u001F' + answer)
          return { ended: () => ({ code: 0, out: said.join('\u001E'), says: '' }), stop: () => undefined }
        },
        close: () => undefined,
        now: () => 0,
        pause: () => Promise.resolve(),
      },
      { captures } = await captureAll(
        desk,
        store,
        [specimen],
        { each: 1000, patience: 1000 },
        { say: () => undefined },
      ),
      capture = captures.get('Excel/' + specimen.name)
    if (capture?.outcome.kind !== 'saved') throw new Error('Nothing was saved')
    const rows = byOffice(specimen, { saved: store.saved(specimen, capture), live: capture.outcome.live, pages: [] })
    return { given, wrong: rows.filter((row) => !same(row)).map(({ at, actual }) => [at, actual]) }
  } finally {
    rmSync(folder, { recursive: true, force: true })
  }
}
const guarded = {
  'locked cell takes a value': false,
  'open cell takes a value': true,
  'locked cell takes a format': true,
  'protected after a wrong password': true,
  'protected after the password': false,
}

it('M04 hands Excel the cells and the password of a protected sheet, and accepts the right answers', async () => {
  expect(await mismatches(named('protected'), guarded)).toEqual({ given: ['A2', 'B2', 'harbour'], wrong: [] })
})
it('M04 shows a protected sheet that takes a value in a locked cell or opens with a wrong password', async () => {
  const { wrong } = await mismatches(named('protected'), {
    ...guarded,
    'locked cell takes a value': true,
    'protected after a wrong password': false,
  })
  expect(wrong).toEqual([
    ['locked cell takes a value · on screen in Office', true],
    ['protected after a wrong password · on screen in Office', false],
  ])
})
it('M04 shows a locked workbook for which Excel answered nothing about a new sheet', async () => {
  const { given, wrong } = await mismatches(named('locked-tabs-with-an-input'), {
    'locked cell takes a value': false,
    'open cell takes a value': true,
    'locked cell takes a format': false,
  })
  expect(given).toEqual(['B2', 'B1'])
  expect(wrong).toEqual([['workbook takes a new sheet · on screen in Office', '(not there)']])
})
it('M04 leaves the script of every other file as it was', () => {
  expect(scriptFor('Excel', false)).not.toBe(scriptFor('Excel', false, true))
  expect(() => scriptFor('Word', false, true)).toThrow()
})
