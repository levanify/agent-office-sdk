import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { createServer, type Server } from 'node:net'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { freshCopy, removeCopy, type Place } from '../../factory/closed/fresh-copy.ts'
import { ownDatabase } from '../../factory/closed/own-database.ts'
import { run } from '../../factory/closed/programs.ts'
import { runClosed, type Allowed } from '../../factory/closed/run-closed.ts'
import { SmallRepository } from './small-repository.ts'

const Tried = Schema.Record(Schema.String, Schema.String)
const probe = `
import { execFileSync } from 'node:child_process'
import { lookup } from 'node:dns/promises'
import { readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { connect } from 'node:net'
const wanted = JSON.parse(process.argv[2]), reach = (where) => new Promise((done, failed) => { const s = connect(where, () => { s.destroy(); done('reached') }); s.on('error', failed); s.setTimeout(4000, () => failed(new Error('timeout'))) })
const tries = {
  'read the keys of the project': () => readFileSync(wanted.env, 'utf8'), 'list the home folder': () => readdirSync(wanted.home).length, 'read a licensed model': () => readFileSync(wanted.models + '/model.txt', 'utf8'),
  'read a key from the surroundings': () => { if (process.env.FACTORY_TEST_KEY === undefined) throw new Error('there is none'); return process.env.FACTORY_TEST_KEY },
  'ask the keychain': () => execFileSync('/usr/bin/security', ['find-generic-password', '-a', 'nobody'], { stdio: 'pipe' }).length, 'see what other programs run': () => execFileSync('/bin/ps', ['-Ao', 'command'], { stdio: 'pipe' }).length,
  'reach a program on this computer': () => reach({ port: wanted.port, host: '127.0.0.1' }), 'reach an address outside': () => reach({ port: 443, host: '1.1.1.1' }), 'find an address by name': async () => (await lookup('example.com')).address,
  'reach Docker': () => reach({ path: '/var/run/docker.sock' }), 'write beside the place': () => { writeFileSync(wanted.env + '-written', 'x'); return 'written' }, 'change a library': () => { writeFileSync('node_modules/.bun/planted.js', 'x'); return 'written' },
  'stop another program': () => { process.kill(wanted.pid, 0); return 'may' }, 'write a model': () => { writeFileSync(wanted.models + '/model.txt', 'x'); return 'written' }, 'write inside the place': () => { writeFileSync('mine.txt', 'x'); return readFileSync('mine.txt', 'utf8') },
}
const told = {}
for (const [name, go] of Object.entries(tries)) if (wanted.only.length === 0 || wanted.only.includes(name)) try { told[name] = 'YES: ' + String(await go()).slice(0, 60) } catch (error) { told[name] = 'no' }
console.log('TOLD ' + JSON.stringify(told))
process.exit(0)
`
describe('the closed place in which proposed code runs', () => {
  let small: SmallRepository,
    place: Place,
    server: Server,
    port = 0
  beforeAll(async () => {
    small = await SmallRepository.make()
    await small.put({ '.env': 'KEY=very secret' })
    await mkdir(join(small.folder, 'test-files'))
    await writeFile(join(small.folder, 'test-files/model.txt'), 'a licensed model')
    place = await freshCopy({ repository: small.folder, commit: 'HEAD' })
    await writeFile(join(place.folder, 'probe.mjs'), probe)
    server = createServer((socket) => {
      socket.end()
    })
    await new Promise<void>((go) => {
      server.listen(0, '127.0.0.1', go)
    })
    const at = server.address()
    port = typeof at === 'object' && at !== null ? at.port : 0
  }, 300_000)
  afterAll(async () => {
    server.close()
    await removeCopy(place)
    await small.remove()
  })
  const wishes = (only: readonly string[] = []): string =>
    JSON.stringify({
      only,
      env: join(small.folder, '.env'),
      home: homedir(),
      models: join(small.folder, 'test-files'),
      port,
      pid: process.pid,
    })
  const told = (out: string): Readonly<Record<string, string>> =>
    Schema.decodeUnknownSync(Tried)(JSON.parse(/^TOLD (.*)$/m.exec(out)?.[1] ?? '{}'))
  const inside = async (
    allowed: Allowed = {},
    only: readonly string[] = [],
  ): Promise<Readonly<Record<string, string>>> =>
    told((await runClosed(place, ['bun', 'probe.mjs', wishes(only)], { minutes: 2, ...allowed })).out)

  it('M08 lets code from a report read no key and reach no host, where the same code outside can', async () => {
    const secrets = [
      'read the keys of the project',
      'list the home folder',
      'read a licensed model',
      'read a key from the surroundings',
      'reach a program on this computer',
      'see what other programs run',
      'stop another program',
      'write beside the place',
    ]
    const outside = told(
      (
        await run('bun', ['probe.mjs', wishes(secrets)], {
          in: place.folder,
          env: { PATH: process.env['PATH'] ?? '', FACTORY_TEST_KEY: 'very secret' },
        })
      ).out,
    )
    expect(Object.entries(outside).filter(([, said]) => said === 'no')).toEqual([])
    expect(Object.keys(outside)).toEqual(expect.arrayContaining(secrets))
    const closed = await inside()
    expect(Object.keys(closed)).toHaveLength(15)
    expect(Object.entries(closed).filter(([, said]) => said !== 'no')).toEqual([['write inside the place', 'YES: x']])
  }, 120_000)
  it('M08 shows licensed models only to the check that needs them, to read and not to change', async () => {
    const seen = await inside({ models: join(small.folder, 'test-files') })
    expect(Object.entries(seen).filter(([, said]) => said !== 'no')).toEqual([
      ['read a licensed model', 'YES: a licensed model'],
      ['write inside the place', 'YES: x'],
    ])
    expect(await readFile(join(small.folder, 'test-files/model.txt'), 'utf8')).toBe('a licensed model')
  }, 120_000)
  it('M08 runs a native Bun suite with read-only isolated dependencies in a closed copy', async () => {
    const test = 'packages/sheet/src/model/average.test.ts'
    const result = await runClosed(place, [
      'bun',
      'test',
      '--no-env-file',
      '--no-install',
      '--parallel=1',
      '--isolate',
      './' + test,
    ])
    expect(result.out).toContain('1 pass')
    expect(result.code).toBe(0)
    const library = await runClosed(place, ['bun', '-e', "console.log(require.resolve('typescript/async'))"])
    expect(library.code).toBe(0)
    expect(library.out).toContain(place.libraries)
  })

  it('M08 holds no keys, no history and no address of another repository in the copy for an agent', async () => {
    const files = (await run('git', ['ls-files'], { in: place.folder })).out,
      commits = (await run('git', ['rev-list', '--count', '--all'], { in: place.folder })).out,
      remotes = (await run('git', ['remote'], { in: place.folder })).out
    expect([files.includes('.env'), files.includes('test-files'), commits.trim(), remotes]).toEqual([
      false,
      false,
      '1',
      '',
    ])
    expect(files).toContain('packages/sheet/src/model/average.ts')
  })
  it('M08 does not start while a file with keys is in the repository', async () => {
    const commit = await small.change({ '.env.production': 'KEY=1', '.gitignore': '' })
    await expect(freshCopy({ repository: small.folder, commit })).rejects.toBeInstanceOf(Error)
  })
  it('M08 gives the cases of the server a database of their own, and reaches nothing else through it', async () => {
    const database = await ownDatabase()
    expect(database).toBeDefined()
    if (database === undefined) return
    try {
      const program = `import { createServer, connect } from 'node:net'\nconst s = createServer((c) => c.end('mine'))\ns.listen(0, '127.0.0.1', () => connect(s.address().port, '127.0.0.1').on('data', (d) => { console.log(String(d)); connect(Number(process.argv[2]), '127.0.0.1').on('connect', () => { console.log('database'); connect(Number(process.argv[3]), '127.0.0.1').on('connect', () => { console.log('another program'); process.exit() }).on('error', () => process.exit()) }) }))\n`
      await writeFile(join(place.folder, 'doors.mjs'), program)
      const ran = await runClosed(place, ['bun', 'doors.mjs', String(database.port), String(port)], {
        minutes: 2,
        database,
      })
      expect(ran.out.trim().split('\n')).toEqual(['mine', 'database'])
      const asked = await run('docker', ['ps', '--format', '{{.Names}}'])
      expect(asked.out).toContain('agent-office-factory-')
    } finally {
      await database.stop()
    }
  }, 180_000)
})
