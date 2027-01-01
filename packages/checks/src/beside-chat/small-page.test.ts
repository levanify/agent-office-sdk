import { execFile } from 'node:child_process'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { chromium } from 'playwright-core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'

describe('the small parts of an editor, in a page of their own', () => {
  let did: Readonly<Record<string, unknown>>, folder: string
  beforeAll(async () => {
    folder = await mkdtemp(join(tmpdir(), 'office-small-page-'))
    const script = join(folder, 'page.js')
    await promisify(execFile)(process.execPath, [
      '--no-env-file',
      'build',
      join(import.meta.dirname, 'small-page.ts'),
      '--target=browser',
      `--outfile=${script}`,
    ])
    const browser = await chromium.launch({ channel: 'chrome' }),
      page = await browser.newPage()
    await page.setContent('<main></main>')
    await page.addScriptTag({ type: 'module', content: await readFile(script, 'utf8') })
    await page.waitForFunction(() => document.title !== '')
    did = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(JSON.parse(await page.title()))
    await browser.close()
  }, 60_000)
  afterAll(() => rm(folder, { recursive: true, force: true }))

  it('T23 goes through a menu and down a column with the keyboard [cap:CHAT-EDIT]', () => {
    expect(did['menu']).toEqual(['cut', 'paste', 'cut'])
    expect(did['grid']).toBe('b2')
  })
  it('W08 finds the letter under the pointer, also behind letters of another look', () => {
    expect(did['letter']).toBe(4)
  })
  it('S01 opens a link without telling the other page where it came from', () => {
    expect(did['link']).toEqual(['https://example.com/', '_blank', 'noopener,noreferrer'])
  })
  it('H14 marks the chosen bar of a chart with a line around it', () => {
    expect(did['mark']).toEqual([255, 0, 0, 255, 0, 0, 0, 0])
  })
  it('L01 pastes a picture of the copied cells without the empty paper around it', () => {
    expect(did['cells']).toEqual({
      asked: ['fetch', { id: 'f_1', what: 'picture', place: 'Costs!B2' }],
      picture: { upload: 'cells.png', width: 13, height: 13 },
    })
  })
  it('L09 prints the pages of a PDF once, under its title', () => {
    expect(did['printed']).toEqual({ prints: 1, title: 'Report', pages: 1 })
  })
  it('L01 asks before somebody types over a linked number', () => {
    expect(did['card']).toEqual({
      text: 'This number comes from Budget, Costs!B2. Type over it and it no longer updates.',
      said: ['over', 'keep'],
    })
  })
})
