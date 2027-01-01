import { readdir, utimes } from 'node:fs/promises'
import { join } from 'node:path'
import { Effect } from 'effect'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, type Refusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { agentOf, company, idIn, makePlace, numberIn, openOffice, type Company, type Place } from './test-office.ts'

describe('cleaning up', () => {
  let place: Place, office: Office, acme: Company, origin: string
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const onDisk = async (): Promise<readonly string[]> =>
    (await readdir(place.folder, { recursive: true, withFileTypes: true }))
      .filter((f) => f.isFile())
      .map((f) => join(f.parentPath, f.name))
      .sort()
  const expectOnDisk = (pick: (files: readonly string[]) => unknown) =>
    expect.poll(async () => pick(await onDisk()), { timeout: 10_000 })
  const ages = async (table: string, columns: readonly string[], days: number): Promise<void> => {
    for (const c of columns)
      await place.database.ask(`update ${table} set ${c} = ${c} - make_interval(days => $1)`, [days])
  }
  const counted = async (table: string): Promise<number> =>
    Number((await place.database.ask(`select count(*)::int as n from ${table}`))[0]?.['n'])
  const uploaded = async (name: string, text: string): Promise<string> => {
    const bytes = new TextEncoder().encode(text),
      sent = await acme.boss.do('upload', { name, size: bytes.length })
    expect(
      (
        await fetch(idIn(sent, 'url'), {
          method: 'PUT',
          body: bytes,
          headers: { 'content-type': 'application/octet-stream' },
        })
      ).status,
    ).toBe(200)
    return idIn(sent, 'uploadId')
  }
  const later = async (days: number): Promise<void> => {
    await ages('export', ['ends_at'], days)
    await ages('upload', ['ends_at', 'arrived_at'], days)
    await ages('look', ['at'], days)
    await ages('request', ['started_at'], days)
    await ages('snapshot', ['at'], days)
    await ages('job', ['due_at', 'done_at'], days)
  }

  it('P06 deletes downloads and uploads that have ended from the disk, and keeps the original of an uploaded file', async () => {
    const before = new Set(await onDisk()),
      id = idIn(
        await acme.boss.do('create', {
          type: 'document',
          title: 'Kept',
          from: await uploaded('kept.notes', 'one'),
          in: acme.shared,
        }),
      )
    const its = new Set((await onDisk()).filter((f) => !before.has(f)))
    await uploaded('never used.notes', 'two')
    await acme.boss.do('download', { id, format: 'office' })
    expect((await onDisk()).filter((f) => !before.has(f))).toHaveLength(its.size + 2)
    await office.care.clean()
    expect((await onDisk()).filter((f) => !before.has(f))).toHaveLength(its.size + 2)
    await later(2)
    await office.care.clean()
    await expectOnDisk((files) => files.filter((f) => !before.has(f))).toEqual([...its])
    expect([await counted('export'), await counted('upload')]).toEqual([0, 0])
    expect(await acme.boss.lines(id)).toEqual(['one'])
    const original = await fetch(idIn(await acme.boss.do('download', { id, format: 'original' }), 'url'))
    expect(await original.text()).toBe('one')
  })
  it('E07 forgets what nobody can use any more, and nothing that the history needs', async () => {
    const id = await acme.boss.note('Long life', [0], acme.shared),
      agent = await agentOf(acme.boss)
    for (let n = 1; n <= 12; n++) {
      await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { number: n } }])
      await place.database.ask(
        "insert into job (organisation_id, id, what, about) values ($1, $2, 'save a snapshot', $3)",
        [acme.id, `j_${n}`, id],
      )
      await office.care.run()
    }
    await agent.read(id)
    await place.database.ask("update session set heard_at = now() - interval '31 days' where kind = 'agent'")
    const [looks, snapshots, changes] = [await counted('look'), await counted('snapshot'), await counted('change')]
    await later(31)
    await office.care.clean()
    expect(await counted('look')).toBe(0)
    expect(looks).toBeGreaterThan(0)
    expect(await counted('snapshot')).toBe(snapshots - 11)
    await expectOnDisk((files) => files.length).toBe(
      snapshots - 11 + (await counted('artifact where original is not null')),
    )
    expect(await counted('change')).toBe(changes)
    await office.care.clean()
    expect(await counted("session where kind = 'agent'")).toBe(0)
    const fresh = openOffice(place, { server: 'fresh' }),
      again = acme.boss.on(fresh)
    expect(await again.lines(id)).toEqual(['12'])
    for (const [revision, line] of [
      [1, '0'],
      [2, '1'],
      [7, '6'],
      [12, '11'],
    ] as const)
      expect(await again.lines(id, { revision })).toEqual([line])
    await fresh.close()
  }, 60_000)
  it('T17 empties the bin after 30 days, with everything that belonged to the file, and leaves the others', async () => {
    const before = await onDisk(),
      id = await acme.boss.note('Thrown away', ['x'], acme.shared),
      stays = await acme.boss.note('Stays', ['y'], acme.shared)
    expect(
      isRefusal(await acme.boss.approve(await acme.boss.send('delete', { id, changeId: acme.boss.changeId() }))),
    ).toBe(false)
    const goes = async (days: number): Promise<Reply | Refusal> => {
      await ages('artifact', ['gone_at'], days)
      await office.care.clean()
      return acme.boss.send('fetch', { id, what: 'content' })
    }
    expect(await goes(29)).not.toMatchObject({ refused: 'not_found' })
    expect(await goes(1)).toMatchObject({ refused: 'not_found' })
    expect(await acme.boss.lines(stays)).toEqual(['y'])
    await expectOnDisk((files) => files.length).toBe(before.length + 1)
  })
  it('V04 removes files from the disk that no record knows, when they are a day old', async () => {
    const { files } = office.effect.keeper.world,
      [old, fresh] = [
        await Effect.runPromise(files.put(acme.id, 'lost', new Uint8Array([1]))),
        await Effect.runPromise(files.put(acme.id, 'lost', new Uint8Array([2]))),
      ],
      known = (await onDisk()).length,
      yesterday = new Date(Date.now() - 25 * 3_600_000)
    for (const file of (await onDisk()).filter((f) => !f.endsWith(fresh))) await utimes(file, yesterday, yesterday)
    await office.care.clean()
    await place.database.ask("update job set due_at = now() where what = 'remove lost files'")
    await office.care.run()
    await expectOnDisk((there) => [
      there.length,
      there.some((f) => f.endsWith(old)),
      there.some((f) => f.endsWith(fresh)),
    ]).toEqual([known - 1, false, true])
  })
  it('E06 does the work of a server that died on another one', async () => {
    const id = await acme.boss.note('Half done', [1], acme.shared),
      other = openOffice(place, { server: 'other' })
    await office.care.run()
    await place.database.ask(
      "insert into job (organisation_id, id, what, about, taken_until, claim, tries) values ($1, 'j_died', 'save a snapshot', $2, now() + interval '5 minutes', 'k_gone', 1)",
      [acme.id, id],
    )
    const snapshots = async () =>
      (await place.database.ask('select revision::int as r from snapshot where artifact_id = $1 order by 1', [id])).map(
        (r) => r['r'],
      )
    await other.care.run()
    expect(await snapshots()).toEqual([0])
    await place.database.ask("update job set taken_until = now() - interval '1 second' where id = 'j_died'")
    await other.care.run()
    expect(await snapshots()).toEqual([0, numberIn(await acme.boss.read(id))])
    await other.close()
  })
})
