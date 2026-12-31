import { execFile } from 'node:child_process'
import { createHash } from 'node:crypto'
import { mkdir, mkdtemp, readFile, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { promisify } from 'node:util'
import { signHostPerson } from '@agent-access/client'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { filesInGuide } from '../../factory/customer/guide.ts'
import { version } from '../server/release-version.ts'
import { holderOf, type Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

async function firstFile(address: string, secret: string): Promise<string> {
  const root = join(import.meta.dirname, '../../../..')
  const guide = await readFile(join(root, 'docs/guide/put-it-in-your-app.md'), 'utf8')
  expect(
    createHash('sha256')
      .update(guide.replaceAll(new RegExp(`(office-[a-z]+-)${RegExp.escape(version)}`, 'g'), '$10.1.0'))
      .digest('hex'),
    'Repeat the independent onboarding trial when the guide changes',
  ).toBe('a5f561e709e0972e1cb4f803e94706dae5a0f63d81d026e6e99cae8c7afbb8aa')
  const folder = await mkdtemp(join(tmpdir(), 'office-guide-sign-in-'))
  try {
    const files = filesInGuide(guide)
    for (const name of ['office-token.ts', 'first-file.ts']) {
      const file = files.find((entry) => entry.name === name)
      if (file === undefined) throw new Error('Guide lacks ' + name)
      await writeFile(join(folder, name), file.text.replace('http://localhost:4200', address))
    }
    await mkdir(join(folder, 'node_modules/@agent-access'), { recursive: true })
    await symlink(
      await realpath(join(root, 'packages/server/node_modules/@agent-access/client')),
      join(folder, 'node_modules/@agent-access/client'),
      'dir',
    )
    const { stdout } = await promisify(execFile)(process.execPath, ['--no-env-file', '--no-install', 'first-file.ts'], {
      cwd: folder,
      env: { HOME: folder, PATH: dirname(process.execPath), HOST_APP_SECRET: secret },
      timeout: 30000,
    })
    const link = new URL(stdout.trim())
    expect(link.origin + link.pathname).toBe('http://localhost:4310/')
    return Schema.decodeUnknownSync(Schema.String.check(Schema.isMinLength(1)))(link.searchParams.get('file'))
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}

it('T10 creates and reopens a private budget with the signed embedding guide [cap:WORK-H4]', async () => {
  const site = await Site.open()
  try {
    await site.found()
    const id = await firstFile(site.address, site.hostApp.secret)
    const login = async (person = 'user-7', name = 'Nia') =>
      holderOf(
        site.office,
        await signHostPerson(site.hostApp.secret, site.address, {
          id: person,
          name,
          organizations: [{ id: 'customer', name: 'Customer', role: 'member' }],
        }),
      )
    const budget = async (who: Caller) => who.read(id, { place: 'Sheet1!B2:B4' })
    const nia = await login()
    expect(await budget(nia)).toMatchObject({
      revision: 1,
      cells: [[{ value: 120 }], [{ value: 80 }], [{ value: 200, formula: '=SUM(B2:B3)' }]],
    })
    await nia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[145]] }])
    const other = await login('user-8', 'Eli')
    expect(await other.send('fetch', { id, what: 'content' })).toMatchObject({ refused: 'not_found' })
    expect(await budget(await login())).toMatchObject({
      revision: 2,
      cells: [[{ value: 145 }], [{ value: 80 }], [{ value: 225, formula: '=SUM(B2:B3)' }]],
    })
  } finally {
    await site.close()
  }
})
