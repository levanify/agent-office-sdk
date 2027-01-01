import { spawnSync } from 'node:child_process'
import { cp, mkdtemp, rm, symlink } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'

it('V01 explains how to build an absent app before opening a database or reading trial data [cap:WORK-H4]', async () => {
  const app = fileURLToPath(new URL('../../../../app/', import.meta.url))
  const cwd = await mkdtemp(join(tmpdir(), 'office-no-page-'))
  try {
    await cp(join(app, 'src/server'), join(cwd, 'app/src/server'), { recursive: true })
    await symlink(join(app, 'node_modules'), join(cwd, 'app/node_modules'), 'dir')
    const {
      status: code,
      stdout,
      stderr,
    } = spawnSync(process.execPath, ['app/src/server/start.ts'], {
      cwd,
      encoding: 'utf8',
      timeout: 15_000,
      env: { HOME: cwd, PATH: dirname(process.execPath), OFFICE_TRIAL_FILE: 'absent' },
    })
    expect({ code, stdout, stderr }).toEqual({
      code: 1,
      stdout: '',
      stderr:
        'The server did not start. The app is not built yet. Run pnpm --filter @office/app build, then start again\n',
    })
  } finally {
    await rm(cwd, { recursive: true, force: true })
  }
})
