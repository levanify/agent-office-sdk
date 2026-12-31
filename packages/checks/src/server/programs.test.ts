import { execFile } from 'node:child_process'
import { chmod, cp, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createServer } from 'node:http'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { localFolder, readLicence } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { company, makePlace, openOffice, saying, toolsOfTests, type Place } from './test-office.ts'

const root = fileURLToPath(new URL('../../../../', import.meta.url)),
  path = process.env['PATH'] ?? ''
interface Said {
  readonly code: unknown
  readonly says: string
  readonly wrong: string
}
interface Run {
  readonly cwd?: string
  readonly env?: Readonly<Record<string, string>>
}
const runs = (program: string, args: readonly string[], { cwd = root, env = {} }: Run = {}): Promise<Said> =>
  new Promise((go) => {
    execFile(program, args, { cwd, env: { PATH: path, ...env } }, (error, says, wrong) => {
      go({ code: error === null ? 0 : error.code, says, wrong })
    })
  })
const script = async (file: string, ...lines: readonly string[]): Promise<void> => {
  await writeFile(file, ['#!/bin/sh', ...lines, ''].join('\n'))
  await chmod(file, 0o755)
}

describe('the programs that a customer runs', () => {
  let folder: string, place: Place
  const program = (name: string, args: readonly string[] = [], more: Run['env'] = {}): Promise<Said> => {
    const owner = new URL(place.database.owner)
    owner.password = ''
    return runs(process.execPath, ['--no-env-file', '--no-install', `app/src/server/${name}.ts`, ...args], {
      env: {
        PATH: `${folder}:${path}`,
        OFFICE_DATABASE: owner.href,
        OFFICE_DATABASE_PASSWORD: place.database.password,
        OFFICE_FILES: place.folder,
        OFFICE_ADDRESS: 'http://localhost:1',
        ...more,
      },
    })
  }
  beforeAll(async () => {
    folder = await mkdtemp(join(tmpdir(), 'office-programs-'))
    place = await makePlace()
    const { program: docker, first } = toolsOfTests()
    for (const tool of ['pg_dump', 'pg_restore'])
      await script(join(folder, tool), `exec ${docker} ${first.join(' ')} ${tool} "$@"`)
  }, 120_000)
  afterAll(async () => {
    await place.drop()
    await rm(folder, { recursive: true, force: true })
  })

  it('V10 brings back with the restore program what the backup program wrote, and says so when a folder is missing [cap:WORK-H4]', async () => {
    const copy = join(folder, 'backup'),
      before = openOffice(place),
      { boss } = await company(before, 'acme'),
      file = await boss.note('Plan', ['one'])
    expect(await program('backup', [copy])).toMatchObject({ code: 0, wrong: '', says: saying(copy) })
    await boss.note('Later', ['two'])
    await before.close()
    expect(await program('restore', [copy])).toMatchObject({ code: 1, wrong: saying('--open-without-knowing') })
    expect(await program('restore', [copy, '--open-without-knowing'])).toMatchObject({
      code: 0,
      says: saying('generation g2'),
    })
    const after = openOffice(place)
    try {
      const found = async (query: string): Promise<unknown> => (await boss.on(after).do('search', { query }))['results']
      expect(await found('Plan')).toEqual([expect.objectContaining({ id: file })])
      expect(await found('Later')).toEqual([])
    } finally {
      await after.close()
    }
    expect(await program('restore', ['--forget-before'])).toMatchObject({ code: 0, says: saying('1 databases') })
    expect(await program('backup', [copy])).toEqual({
      code: 1,
      says: '',
      wrong: `The folder ${copy} is not empty. Name a new one for each backup\n`,
    })
    expect(await program('backup')).toMatchObject({ code: 1, says: '', wrong: saying('folder') })
    expect(await program('restore')).toMatchObject({ code: 1, says: '', wrong: saying('--as-it-was') })
  }, 120_000)
  it('V01 tells the owner in one sentence why the server did not start', async () => {
    const taken = createServer().listen(0, '127.0.0.1')
    await new Promise((go) => taken.once('listening', go))
    const at = taken.address()
    try {
      if (at === null || typeof at === 'string') throw new Error('No port')
      expect(await program('serve', [], { OFFICE_PORT: String(at.port) })).toMatchObject({
        code: 1,
        wrong: saying('Another program uses this port already'),
      })
      expect(await program('serve', [], { OFFICE_ADDRESS: '' })).toMatchObject({
        code: 1,
        wrong: saying('OFFICE_ADDRESS'),
      })
    } finally {
      taken.close()
    }
  }, 120_000)
  it('V01 keeps local files in the folder .local, and says that Docker has to run when the local database cannot start', async () => {
    expect(localFolder()).toBe(join(root, '.local/'))
    const without = await mkdtemp(join(folder, 'no-docker-'))
    await script(join(without, 'docker'), 'echo "Cannot connect to the Docker daemon" >&2', 'exit 1')
    for (const starts of ['startLocally({})', 'startLocalDatabase()'])
      expect(
        await runs(
          process.execPath,
          ['--no-env-file', '--no-install', '-e', `(await import("@office/server")).${starts}`],
          { cwd: join(root, 'packages/checks'), env: { PATH: `${without}:${path}` } },
        ),
      ).toMatchObject({ code: 1, wrong: saying('Docker has to be installed and running') })
  }, 60_000)
  it('V03 signs a licence that a server with the public key accepts, and never writes over a key', async () => {
    const licence = (...args: readonly string[]): Promise<Said> =>
        runs(process.execPath, ['--no-env-file', '--no-install', 'packaging/licence.mjs', ...args]),
      keys = join(folder, 'keys'),
      file = join(folder, 'acme.licence')
    expect(await licence('pair', keys)).toMatchObject({ code: 0, wrong: '' })
    const wishes = ['--key', join(keys, 'private.pem'), '--customer', 'Acme Ltd', '--last-day', '2999-12-31']
    expect(await licence('sign', file, ...wishes)).toMatchObject({ code: 0, wrong: '' })
    expect(
      await readLicence(await readFile(file, 'utf8'), await readFile(join(keys, 'public.pem'), 'utf8')),
    ).toMatchObject({
      customer: 'Acme Ltd',
      lastDay: '2999-12-31',
    })
    expect(await licence('pair', keys)).toMatchObject({ code: 1, says: '' })
    expect(await licence('pair', join(root, 'app'))).toMatchObject({ code: 1, says: '' })
  })
})

describe('the scripts beside the image, with a Docker that writes down what it is asked', () => {
  let folder: string
  const runsWith = async (
      name: string,
      args: readonly string[],
      fails: string,
    ): Promise<Said & { readonly asked: string }> => {
      const log = join(folder, 'asked')
      await writeFile(log, '')
      await script(
        join(folder, 'docker'),
        `echo "$@" >> ${log}`,
        'case "$*" in *"ps --status running"*) echo there;; esac',
        `case "$*" in *"${fails}"*) exit 1;; esac`,
      )
      const said = await runs(join(folder, name), args, { cwd: tmpdir(), env: { PATH: `${folder}:${path}` } })
      return { ...said, asked: await readFile(log, 'utf8') }
    },
    never = 'nothing fails'
  beforeAll(async () => {
    folder = await mkdtemp(join(tmpdir(), 'office-scripts-'))
    for (const name of ['start.sh', 'backup.sh', 'restore.sh'])
      await cp(join(root, 'packaging/container', name), join(folder, name))
  })
  afterAll(() => rm(folder, { recursive: true, force: true }))

  it('V01 starts and waits, and fails with the last lines of the server when it did not start [cap:WORK-H4]', async () => {
    expect(await runsWith('start.sh', [], never)).toMatchObject({ code: 0, asked: saying('up --detach --wait') })
    expect(await runsWith('start.sh', [], 'up --detach')).toMatchObject({ code: 1, asked: saying('logs') })
  })
  it('V10 writes a backup under the name that somebody gives, or under the time', async () => {
    expect((await runsWith('backup.sh', ['friday'], never)).asked).toContain('server/backup.js backups/friday\n')
    expect((await runsWith('backup.sh', [], never)).asked).toMatch(
      /server\/backup\.js backups\/\d{4}-\d\d-\d\d-\d{6}\n/,
    )
    expect(await runsWith('backup.sh', [], 'backup.js')).toMatchObject({ code: 1 })
  })
  it('V10 stops the server before it restores, and starts it again only when nothing was restored', async () => {
    const steps = (asked: string): readonly string[] => asked.match(/stop server|restore\.js.*|start server/g) ?? [],
      done = await runsWith('restore.sh', ['backups/friday', '--as-it-was'], never),
      failed = await runsWith('restore.sh', ['backups/friday'], 'restore.js')
    expect([done.code, steps(done.asked)]).toEqual([0, ['stop server', 'restore.js backups/friday --as-it-was']])
    expect([failed.code, steps(failed.asked)]).toEqual([
      1,
      ['stop server', 'restore.js backups/friday', 'start server'],
    ])
  })
})
