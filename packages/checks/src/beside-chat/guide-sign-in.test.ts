import { execFile } from 'node:child_process'
import { createHash, createPrivateKey, randomUUID } from 'node:crypto'
import { mkdir, mkdtemp, readFile, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { filesInGuide } from '../../factory/customer/guide.ts'
import { Browser } from '../server/browser.ts'
import { messageFrom } from '../server/own-application.ts'
import { version } from '../server/release-version.ts'
import { Caller } from '../server/test-office.ts'
import { Site } from './site.ts'

async function firstFile(address: string, key: string): Promise<string> {
  const root = join(import.meta.dirname, '../../../..')
  const guide = await readFile(join(root, 'docs/guide/put-it-in-your-app.md'), 'utf8')
  expect(
    createHash('sha256').update(guide.replaceAll(version, '0.1.0')).digest('hex'),
    'Repeat the independent onboarding trial when the guide changes',
  ).toBe('bdb987ceffd3c4783a0bf0139755137ff1ced3e0bea7a4135e248c3751f2d012')
  const folder = await mkdtemp(join(tmpdir(), 'office-guide-sign-in-'))
  try {
    const files = filesInGuide(guide)
    for (const name of ['office-token.ts', 'first-file.ts']) {
      const file = files.find((entry) => entry.name === name)
      if (file === undefined) throw new Error('Guide lacks ' + name)
      await writeFile(join(folder, name), file.text.replace('http://localhost:4200', address))
    }
    await writeFile(join(folder, 'office-key.json'), key, { mode: 0o600 })
    await mkdir(join(folder, 'node_modules'))
    await symlink(
      await realpath(join(root, 'packages/server/node_modules/jose')),
      join(folder, 'node_modules/jose'),
      'dir',
    )
    const { stdout } = await promisify(execFile)(process.execPath, ['--no-env-file', '--no-install', 'first-file.ts'], {
      cwd: folder,
      env: { HOME: folder, PATH: dirname(process.execPath) },
      timeout: 30000,
    })
    const link = new URL(stdout.trim())
    expect(link.origin + link.pathname).toBe('http://localhost:4310/')
    return z.string().min(1).parse(link.searchParams.get('file'))
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}

it('T10 creates and reopens a private budget with the signed embedding guide [cap:WORK-H4]', async () => {
  const site = await Site.open()
  try {
    await site.found()
    const key = await site.signingKey('Customer app')
    const id = await firstFile(site.address, JSON.stringify(key))
    const signing = { ...key, secret: createPrivateKey(key.privateKey) }
    const login = async (sub = 'user-7', name = 'Nia') => {
      const message = messageFrom(signing, {
        sub,
        name,
        email: name.toLowerCase() + '@customer.example',
        jti: randomUUID(),
      })
      const answer = await new Browser(site.address).post('/v1/sign-in', { message })
      expect(answer.status).toBe(200)
      return new Caller(site.office, z.object({ token: z.string().min(1) }).parse(answer.json).token)
    }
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
