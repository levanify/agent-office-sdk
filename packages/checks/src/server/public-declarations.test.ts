import { mkdtemp, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'

it('V01 emits declarations for all ten public SDK entries under strict types [cap:WORK-H4]', async () => {
  const root = fileURLToPath(new URL('../../../../', import.meta.url))
  const modules = ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server', 'react', 'pdf', 'office-addins']
  const folder = await realpath(await mkdtemp(join(tmpdir(), 'office-declarations-')))
  try {
    const config = join(folder, 'tsconfig.json')
    await writeFile(
      config,
      JSON.stringify({
        extends: join(root, 'tsconfig.server.json'),
        compilerOptions: {
          noEmit: false,
          declaration: true,
          emitDeclarationOnly: true,
          rootDir: root,
          outDir: folder,
          typeRoots: [join(root, 'node_modules/@types')],
        },
        include: modules.map((name) => join(root, 'packages', name, 'src')),
        exclude: ['**/*.test.ts', '**/*.test.tsx', '**/*.cases.ts', '**/*.cases.tsx'].map((pattern) =>
          join(root, 'packages', pattern),
        ),
      }),
    )
    const compiler = Bun.spawn(
      [
        process.execPath,
        '--no-env-file',
        '--no-install',
        'node_modules/typescript/bin/tsc',
        '-p',
        config,
        '--pretty',
        'false',
      ],
      { cwd: root, stdout: 'pipe', stderr: 'pipe', env: { GOMAXPROCS: '2' } },
    )
    const [code, out, errors] = await Promise.all([
      compiler.exited,
      Bun.readableStreamToText(compiler.stdout),
      Bun.readableStreamToText(compiler.stderr),
    ])
    expect(errors).toBe('')
    expect(out.match(/error TS[0-9]+/g) ?? []).toEqual([])
    expect(code).toBe(0)
    for (const name of modules)
      expect(await readFile(join(folder, 'packages', name, 'src/public.d.ts'), 'utf8')).toContain('export')
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 240_000)
