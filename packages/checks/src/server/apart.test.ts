import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  agentOf,
  anyText,
  company,
  whomOf,
  good,
  idIn,
  makePlace,
  openOffice,
  everybodyIn,
  type Company,
  type Place,
} from './test-office.ts'
import type { ActionName } from '@office/core'
import type { Office } from '@office/server'

describe('organisations stay apart', () => {
  let place: Place, office: Office, acme: Company, rival: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    rival = await company(office, 'rival')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  it('P01 refuses every ID of another organisation in every action with the words of an ID that does not exist', async () => {
    const id = await acme.boss.note('Takeover', ['secret 1'], acme.shared),
      folder = idIn(await acme.boss.do('create', { type: 'folder', title: 'Hidden', in: acme.shared })),
      agent = await agentOf(acme.boss)
    const change = await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'secret 2' } }]),
      draft = idIn(await acme.boss.edit(id, [{ edit: 'deleteLine', at: 'L1' }], { draft: 'new' }), 'draft')
    const asked =
        idIn(await agent.do('delete', { id }), 'approvalUrl')
          .split('/')
          .at(-1) ?? '',
      up = idIn(await acme.boss.do('upload', { name: 'a.txt', size: 3 }), 'uploadId'),
      own = await rival.boss.note('Own', ['x'], rival.shared),
      look = await rival.boss.read(own)
    const base = { request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: 0 },
      tries: readonly (readonly [ActionName, (id: string) => Readonly<Record<string, unknown>>, readonly string[]])[] =
        [
          ['fetch', (x) => ({ id: x }), [id, folder, acme.shared, asked]],
          ['fetch', (x) => ({ id: own, draft: x }), [draft]],
          ['download', (x) => ({ id: x, format: 'office' }), [id]],
          ['open', (x) => ({ id: x }), [id, folder, acme.shared]],
          ['edit', (x) => ({ ...base, id: x, edits: [{ edit: 'deleteLine', at: 'L1' }] }), [id, acme.shared]],
          [
            'edit',
            (x) => ({
              ...base,
              id: own,
              edits: [{ edit: 'insertLine', after: 'start', line: { from: x, address: 'total' } }],
            }),
            [id],
          ],
          ['edit', (x) => ({ ...base, id: own, draft: x, edits: [{ edit: 'deleteLine', at: 'L1' }] }), [draft]],
          ['undo', (x) => ({ of: [x] }), [idIn(change, 'change')]],
          ['restore', (x) => ({ id: x, revision: 1, baseRevision: 2 }), [id, folder]],
          ['merge', (x) => ({ id: own, draft: x, baseRevision: 0 }), [draft]],
          [
            'share',
            (x) => ({ id: x, change: { kind: 'give', to: everybodyIn(acme), role: 'viewer' } }),
            [id, acme.shared],
          ],
          ['share', (x) => ({ id: own, change: { kind: 'move', to: x } }), [acme.shared]],
          ['share', (x) => ({ id: own, change: { kind: 'give', to: x, role: 'viewer' } }), [whomOf(acme, 'boss')]],
          ['delete', (x) => ({ id: x }), [id, folder]],
          ['decide', (x) => ({ id: x, decisions: [{ item: x, choice: 'approve' }] }), [asked, draft]],
          ['create', (x) => ({ type: 'document', title: 't', from: x }), [id, up]],
          ['create', (x) => ({ type: 'document', title: 't', in: x }), [folder, acme.shared]],
          ['search', (x) => ({ where: x, query: 'secret' }), [acme.shared, folder]],
        ]
    for (const [action, input, real] of tries)
      for (const x of real) {
        const at = x.indexOf('_'),
          forged = x.startsWith('member:')
            ? 'member:org_9999:usr_9999'
            : `${x.slice(0, at)}_${'z'.repeat(x.length - at - 1)}`,
          send = (its: string) =>
            rival.boss.send(action, {
              ...(['fetch', 'download', 'open', 'search'].includes(action) ? {} : { changeId: rival.boss.changeId() }),
              ...input(its),
            })
        const [got, none] = [await send(x), await send(forged)]
        expect({ action, got }).toMatchObject({ action, got: { refused: anyText() } })
        expect({ action, got }).toEqual({ action, got: none })
      }
    expect((await rival.boss.do('search', { query: 'secret Takeover' }))['results']).toEqual([])
    expect((await rival.boss.do('search', { where: id }))['results']).toEqual([])
    expect(await acme.boss.lines(id)).toEqual(['secret 2'])
  })
  it('P01 gives the server no row of any table without a session, and only rows of one organisation with one', async () => {
    const tables = (
      await place.database.ask(
        "select c.relname as name, c.relrowsecurity as guarded, exists (select from pg_attribute a where a.attrelid = c.oid and a.attname = 'organisation_id') as owned from pg_class c join pg_namespace n on n.oid = c.relnamespace where n.nspname = 'public' and c.relkind = 'r' and c.relname <> 'migration'",
      )
    ).map((r) => ({ name: String(r['name']), guarded: r['guarded'], owned: r['owned'] === true }))
    expect(tables.filter((t) => t.guarded !== true)).toEqual([])
    expect(tables.length).toBeGreaterThan(30)
    const seen: string[] = []
    for (const { name, owned } of tables) {
      for (const account of ['office_app', 'office_work', 'office_door']) {
        const [may] = await place.database.ask('select has_table_privilege($1, $2, $3) as may', [
          account,
          `"${name}"`,
          'select',
        ])
        if (may?.['may'] !== true) continue
        const [rows] = await place.database
          .ask(`with x as (select set_config('role', '${account}', false)) select 1 as n from x`)
          .then(() => place.database.ask(`select count(*)::int as n from "${name}"`))
          .finally(() => place.database.ask("select set_config('role', 'none', false)"))
        if (Number(rows?.['n']) > 0 && name !== 'installation') seen.push(`${account} ${name}`)
      }
      if (owned)
        expect(
          await place.database.ask(`select count(*)::int as n from "${name}" where organisation_id is null`),
        ).toEqual([{ n: 0 }])
    }
    expect(seen).toEqual([])
  })
  it('P01 refuses a context that the server made up for itself', async () => {
    const got = await place.database
      .ask("select set_config('office.context', $1, false)", [
        JSON.stringify([acme.id, 'u_x', 's_x', '', [everybodyIn(acme)], 'guess']),
      ])
      .then(() => place.database.ask('select here() as here, door.principals() as principals'))
    expect(got).toEqual([{ here: null, principals: null }])
  })
  it('P02 finds only what a person may open, also by the words inside', async () => {
    const id = await acme.boss.note('Quarter', ['zebra forecast'], acme.shared)
    good(
      await acme.boss.approve(
        await acme.boss.send('share', {
          id: acme.shared,
          change: { kind: 'give', to: everybodyIn(acme), role: 'viewer' },
          changeId: acme.boss.changeId(),
        }),
      ),
    )
    expect((await acme.boss.do('search', { query: 'zebra' }))['results']).toMatchObject([
      { id, place: 'L1', text: 'zebra forecast' },
    ])
    expect((await rival.boss.do('search', { query: 'zebra' }))['results']).toEqual([])
    await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'lion forecast' } }])
    expect((await acme.boss.do('search', { query: 'zebra' }))['results']).toEqual([])
    expect((await acme.boss.do('search', { query: 'lion' }))['results']).toMatchObject([{ id }])
  })
})
