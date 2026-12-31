import { execFile } from 'node:child_process'
import { cp, mkdir, mkdtemp, readdir, readFile, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

it('T13 retries through the public entry point of an offline SDK installation [cap:WORK-K1]', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-action-consumer-'))
  const source = join(folder, 'source')
  const run = async (cwd: string, ...args: readonly string[]) =>
    (
      await promisify(execFile)(process.execPath, ['--no-env-file', ...args], {
        cwd,
        env: { PATH: process.env['PATH'], HOME: folder, BUN_INSTALL_CACHE_DIR: join(folder, 'cache') },
      })
    ).stdout
  try {
    await mkdir(source)
    const core = join(import.meta.dirname, '../../../core')
    for (const entry of ['package.json', 'src']) await cp(join(core, entry), join(source, entry), { recursive: true })
    await run(source, 'pm', 'pack', '--ignore-scripts', '--destination', folder)
    const archives = (await readdir(folder)).filter((name) => name.endsWith('.tgz'))
    expect(archives).toHaveLength(1)
    const pin = Schema.decodeUnknownSync(
      Schema.Struct({ dependencies: Schema.Struct({ effect: Schema.String.check(Schema.isMinLength(1)) }) }),
    )(JSON.parse(await readFile(join(source, 'package.json'), 'utf8')))
    await rm(source, { recursive: true })
    const installed = await realpath(join(core, 'node_modules/effect'))
    const library = Schema.decodeUnknownSync(Schema.Struct({ name: Schema.Literal('effect'), version: Schema.String }))(
      JSON.parse(await readFile(join(installed, 'package.json'), 'utf8')),
    )
    expect(library.version).toBe(pin.dependencies.effect)
    await cp(installed, source, { recursive: true })
    await run(source, 'pm', 'pack', '--ignore-scripts', '--destination', folder)
    await rm(source, { recursive: true })
    const dependency = 'file:./effect-' + library.version + '.tgz'
    await writeFile(
      join(folder, 'package.json'),
      JSON.stringify({
        private: true,
        type: 'module',
        dependencies: { '@office/core': 'file:./' + archives[0], effect: dependency },
        overrides: { effect: dependency },
      }),
    )
    await run(folder, 'install', '--offline', '--ignore-scripts')
    await writeFile(
      join(folder, 'consumer.ts'),
      [
        "import { actionClient, isRefusal, refuse } from '@office/core'",
        'const calls: string[] = []',
        'const client = actionClient(async (name, body) => {',
        "  calls.push(name + ' ' + body['changeId'])",
        "  return calls.length === 1 ? refuse('unreachable', 'Lost') :",
        "    {request:'q_1',seen:'q_1.2',generation:'g1',revision:5,status:'done',change:'h_1'}",
        '})',
        "const args = {id:'f_1',request:'q_1',seen:['q_1.1'],baseRevision:4,changeId:'g1-edit',edits:[{edit:'rename',title:'April'}]}",
        'const extra = {...args, extra:true}',
        "const invalid = await client.act('edit', extra)",
        "if (!isRefusal(invalid) || invalid.refused !== 'invalid' || calls.length !== 0) throw Error('Unexpected dispatch')",
        "const pending = client.prepare('edit', args)",
        'if (isRefusal(pending)) throw Error(pending.message)',
        "args.changeId = 'g1-replacement'",
        'const lost = await pending.send()',
        "if (!isRefusal(lost) || lost.refused !== 'unreachable') throw Error('Expected missing reply')",
        'const done = await pending.send()',
        'if (isRefusal(done)) throw Error(done.message)',
        'const revision: number | undefined = done.revision',
        'console.log(JSON.stringify({calls,revision}))',
      ].join('\n'),
    )
    const config = {
      compilerOptions: {
        strict: true,
        noEmit: true,
        module: 'esnext',
        target: 'esnext',
        moduleResolution: 'bundler',
        allowImportingTsExtensions: true,
        skipLibCheck: true,
      },
      files: ['consumer.ts'],
    }
    await writeFile(join(folder, 'tsconfig.json'), JSON.stringify(config))
    await run(folder, '--no-install', 'check', '--no-script', '--all', '--threads=1')
    expect((await run(folder, '--no-install', 'consumer.ts')).trim()).toBe(
      JSON.stringify({ calls: ['edit g1-edit', 'edit g1-edit'], revision: 5 }),
    )
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 60000)
