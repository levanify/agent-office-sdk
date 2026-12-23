import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'

const script = fileURLToPath(new URL('../../run/deck-editor.mjs', import.meta.url))

it('E05 keeps up with typing, dragging and scrolling in a deck of 150 slides [cap:SL-01] [cap:SL-10]', () => {
  const { status, stdout, stderr } = spawnSync(process.execPath, [script, 'E05 speed'], { encoding: 'utf8' })
  process.stdout.write(stdout)
  expect({ code: status, problems: stderr.trim() }).toEqual({ code: 0, problems: '' })
  expect(stdout).toContain('E05 speed')
}, 600_000)
