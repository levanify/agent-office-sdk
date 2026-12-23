import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'

const script = fileURLToPath(new URL('../../run/doc-editor.mjs', import.meta.url))

it('W08 keeps up with typing and scrolling in a document of about 190 pages [cap:DO-06] [cap:DO-16]', () => {
  const { status, stdout, stderr } = spawnSync(process.execPath, [script, 'W08 speed'], { encoding: 'utf8' })
  process.stdout.write(stdout)
  expect({ code: status, problems: stderr.trim() }).toEqual({ code: 0, problems: '' })
  expect(stdout).toContain('W08 speed')
}, 600_000)
