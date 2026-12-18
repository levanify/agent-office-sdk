import { execFile } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { describe, expect, it } from 'vitest'

describe('the spreadsheet editor when nobody does anything', () => {
  it('R07 rests with a chosen cell, with other people, with a blinking caret and in a hidden tab, and is right again when it is in front', async () => {
    const { stdout } = await promisify(execFile)(process.execPath, [fileURLToPath(new URL('../../run/sheet-editor-speed.mjs', import.meta.url)), 'rest'], { env: { ...process.env, NODE_ENV: 'production' } })
    expect(stdout.split('\n').filter((line) => line.includes('PROBLEM'))).toEqual([])
    expect(stdout.split('\n').filter((line) => line.includes('passes'))).toHaveLength(7)
  }, 120_000)
})
