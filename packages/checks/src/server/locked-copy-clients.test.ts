import { actionClient, type OfficeActionClient } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { compoundParts } from '../engines/compound-bytes.ts'
import { unlockedFile } from '../engines/office-lock.ts'
import { given, sent, sheetWith } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { locked, lockedOffice, opens, password, refusedIn, takesLocked, type LockedOffice } from './locked-files.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, joins, saying, type Caller } from './test-office.ts'

const inside = (bytes: ArrayBuffer | Uint8Array): Uint8Array =>
  unlockedFile(new Map(compoundParts(new Uint8Array(bytes)).map((part) => [part.path, part.bytes])), password)
const textIn = (bytes: Uint8Array): string => {
  const pack = OfficePackage.open(bytes)
  return pack.paths
    .filter((path) => path.endsWith('.xml'))
    .map((path) => pack.text(path) ?? '')
    .join('\n')
}
async function exercise({ office, acme, boss }: LockedOffice, connect: (who: Caller) => OfficeActionClient) {
  const id = await sheetWith(boss, 'Prices', [[5, 7, '=A1*B1']], acme.shared)
  await boss.edit(id, [{ edit: 'addComment', at: 'Sheet1!A1', text: 'Only for editors' }])
  const watcher = await joins(office, acme, `viewer${Math.random().toString(36).slice(2)}`, 'viewer'),
    viewer = connect(await agentOf(watcher)),
    owner = connect(await agentOf(boss)),
    ask = { id, format: 'office' } as const,
    ready = good(await viewer.act('download', ask)),
    { url = '' } = ready
  expect(ready).toHaveProperty('protectUrl', url.replace('/v1/downloads/', '/downloads/').replace('?', '/password?'))
  for (const [body, refused] of [
    [{ password: '' }, 'invalid'],
    [{ password: 'x'.repeat(256) }, 'invalid'],
    [{}, 'invalid'],
  ] as const) {
    const no = await takesLocked(url, body)
    expect([no.status, refusedIn(await no.json()).refused]).toEqual([400, refused])
  }
  const copy = await takesLocked(url, { password })
  expect([copy.status, copy.headers.get('content-disposition')]).toEqual([200, saying('Prices.xlsx')])
  const clean = textIn(inside(await copy.arrayBuffer()))
  expect(clean).toContain('<v>35</v>')
  expect(clean).not.toContain('Only for editors')
  expect((await takesLocked(url, { password })).status).toBe(404)
  const full = await takesLocked(good(await owner.act('download', ask)).url ?? '', { password })
  expect(textIn(inside(await full.arrayBuffer()))).toContain('Only for editors')
  const pdf = good(await owner.act('download', { id, format: 'pdf' }))
  expect(pdf).not.toHaveProperty('protectUrl')
  expect((await takesLocked(pdf.url ?? '', { password })).status).toBe(400)
  expect((await fetch(pdf.url ?? '')).status).toBe(200)
  expect((await takesLocked(url.replace(/key=.*/, `key=ek_${'0'.repeat(64)}`), { password })).status).toBe(404)
}
it('T14 F04 gives each role a locked copy of what it may download, for the installed SDK client [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    await withInstalledClient(async (connect) => exercise(its, connect))
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('T14 F04 gives each role a locked copy of what it may download, over HTTP and MCP [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    for (const over of [(who: Caller) => overHttp(who, its.origin).caller, (who: Caller) => overMcp(who, its.origin)])
      await exercise(its, (who) => actionClient((name, body) => over(who).send(name, body)))
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('F04 gives a locked Word copy on the page behind an agent link until access ends [cap:DO-65]', async () => {
  const its = await lockedOffice()
  try {
    const { office, acme, boss, web } = its,
      id = idIn(await boss.do('create', { type: 'document', title: 'Plan', in: acme.shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Confidential margin' }] }])
    const mia = await joins(office, acme, 'mia', 'viewer'),
      address = async (who: Caller) => {
        const ready = await who.do('download', { id, format: 'office' })
        expect(ready).toHaveProperty('protectUrl')
        const { pathname, search } = new URL(idIn(ready, 'protectUrl'))
        return pathname + search
      },
      first = await address(mia),
      visitor = web(mia),
      form = (again: string) => new URLSearchParams({ password, again })
    expect((await visitor.get(first)).text).toContain('Password')
    const typo = await visitor.post(first, form('typo'))
    expect([typo.status, typo.text]).toEqual([400, saying('The two passwords are not the same')])
    const taken = await fetch(its.origin + first, {
      method: 'POST',
      body: form(password),
      headers: { origin: its.origin },
    })
    expect(taken.status).toBe(200)
    expect(textIn(inside(await taken.arrayBuffer()))).toContain('Confidential margin')
    const second = await address(mia),
      denied = { kind: 'remove', from: `mia@${acme.id.toLowerCase()}.test` }
    good(await boss.approve(await boss.send('share', { id: acme.shared, change: denied, changeId: boss.changeId() })))
    const late = await visitor.post(second, form(password))
    expect([late.status, late.text]).toEqual([404, saying('you may not open it')])
    expect(its.noted).toEqual([])
  } finally {
    await its.close()
  }
}, 180_000)
it('F04 leaves no password in a table, stored file, report or reply [cap:SH-72]', async () => {
  const its = await lockedOffice()
  try {
    const { boss, acme, origin } = its,
      plain = await given(boss, await sheetWith(boss, 'Prices', [[5, 7]], acme.shared)),
      from = await sent(boss, 'Locked.xlsx', locked(plain)),
      replies = [await boss.send('create', { type: 'spreadsheet', title: 'x', from, changeId: boss.changeId() })],
      pages = [
        await opens(origin, boss, from, { password: `${password} wrong` }),
        await opens(origin, boss, from, { password, note: password }),
        await opens(origin, boss, from, { password }),
      ]
    expect(pages.map(({ status }) => status)).toEqual([403, 200, 200])
    const made = await boss.do('create', { type: 'spreadsheet', title: 'x', from, asNew: true }),
      ready = await boss.do('download', { id: idIn(made), format: 'office' })
    expect((await takesLocked(idIn(ready, 'url'), { password })).status).toBe(200)
    const words = JSON.stringify([...replies, made, ready, ...pages.map(({ text }) => text)]),
      kept = await its.stored()
    for (const where of [words, its.told(), await its.tables()]) expect(where).not.toMatch(/Zürich|東京/)
    expect(kept.length).toBeGreaterThan(0)
    for (const bytes of kept)
      for (const written of ['utf8', 'utf16le'] as const)
        expect(bytes.includes(Buffer.from('Zürich', written))).toBe(false)
  } finally {
    await its.close()
  }
}, 180_000)
