import { execFile } from 'node:child_process'
import { mkdir, mkdtemp, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, relative } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { taking } from '@office/core'

const run = promisify(execFile)
const root = fileURLToPath(new URL('../../../../', import.meta.url))

it('V01 compiles a server that finds its installed SDK and can create a real spreadsheet without a runtime in PATH [cap:WORK-H4]', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-compiled-'))
  try {
    const app = join(folder, 'app'),
      server = join(app, 'server'),
      elsewhere = join(folder, 'caller')
    const written = join(server, 'serve.ts'),
      made = join(server, 'serve.js')
    await mkdir(server, { recursive: true })
    await mkdir(elsewhere)
    await symlink(join(root, 'packages/checks/node_modules'), join(app, 'node_modules'))
    await writeFile(join(elsewhere, '.env'), 'OFFICE_UNRELATED=caller')
    await writeFile(join(server, 'licence-key.pem'), 'public fixture')
    await writeFile(
      written,
      `
      import { readFile } from 'node:fs/promises'
      import { fileWorkers } from '@office/server'
      import { Schema } from 'effect'
      if (process.send !== undefined) throw new Error('The worker started the server again')
      const key: string = await readFile(new URL('./licence-key.pem', import.meta.url), 'utf8')
      const pool = fileWorkers(new URL(${JSON.stringify(pathToFileURL(join(root, 'packages/draw/fonts') + '/').href)}), console.error, { workers: 1 })
      try {
        const result = await pool.run('begin', { type: 'spreadsheet', from: { kind: 'empty', title: 'Revenue' }, now: '2026-12-19T00:00:00Z' }, ['tenant'])
        console.log(JSON.stringify({ key, bytes: Schema.decodeUnknownSync(Schema.instanceOf(Uint8Array))(result.snapshot).length, local: process.env.OFFICE_UNRELATED ?? null }))
      } finally { await pool.close() }
    `,
    )
    const env = { PATH: '', TMPDIR: folder }
    const compiler = pathToFileURL(join(root, 'packaging/compile.mjs')).href
    const compile = `import { script } from ${JSON.stringify(compiler)}; process.stdout.write(await script(${JSON.stringify(relative(root, written))}))`
    await writeFile(made, (await run(process.execPath, ['--input-type=module', '-e', compile])).stdout)
    await rm(written)
    const { stdout } = await run(process.execPath, [made], { cwd: elsewhere, env, timeout: 60_000 })
    const report = Schema.decodeUnknownSync(
      taking({ key: Schema.Literal('public fixture'), bytes: Schema.Finite, local: Schema.Null }),
    )(JSON.parse(stdout))
    expect(report.bytes).toBeGreaterThan(0)
  } finally {
    await rm(folder, { force: true, recursive: true })
  }
}, 150_000)
