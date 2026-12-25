import { randomBytes } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import {
  agentOf,
  company,
  good,
  idIn,
  makePlace,
  numberIn,
  openOffice,
  type Company,
  type Place,
} from './test-office.ts'

describe('the bin and the cleaning', () => {
  let place: Place, office: Office, acme: Company
  const faults: unknown[] = []
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, {
      report: (error) => {
        faults.push(error)
      },
    })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const counted = async (from: string, values: readonly unknown[] = []): Promise<number> =>
    Number((await place.database.ask(`select count(*)::int as n from ${from}`, values))[0]?.['n'])
  const bins = async (id: string): Promise<void> => {
    good(await acme.boss.approve(await acme.boss.send('delete', { id, changeId: acme.boss.changeId() })))
  }
  const passes = async (days: number): Promise<void> => {
    for (const [table, column] of [
      ['artifact', 'gone_at'],
      ['folder', 'gone_at'],
      ['draft', 'touched_at'],
      ['job', 'due_at'],
      ['job', 'done_at'],
      ['request', 'started_at'],
      ['look', 'at'],
      ['approval', 'ends_at'],
    ])
      await place.database.ask(`update ${table} set ${column} = ${column} - make_interval(days => $1)`, [days])
  }

  it('T17 leaves a file whole when somebody brings it back while the bin is being emptied', async () => {
    const id = await acme.boss.note('Saved at the last moment', ['one', 'two'], acme.shared)
    await bins(id)
    await passes(31)
    const paused = await pausedAfter(place, 'update', 'artifact', 'old.gone and not new.gone'),
      back = acme.boss.do('restore', { id, baseRevision: 0 })
    await paused.reached()
    const cleaning = office.care.clean()
    await waitsOrEnds(place, cleaning)
    await paused.goOn()
    expect(await back).toMatchObject({ status: 'done' })
    await cleaning
    await paused.drop()
    const fresh = openOffice(place, { server: 'fresh' })
    expect(await acme.boss.on(fresh).lines(id)).toEqual(['one', 'two'])
    await fresh.close()
  })
  it('T17 empties a folder with more files than one round takes, and everything else that is due', async () => {
    const full = idIn(await acme.boss.do('create', { type: 'folder', title: 'Full', in: acme.shared })),
      first = await acme.boss.note('First', ['x'], full)
    await place.database.ask(
      `insert into artifact (organisation_id, workspace_id, id, type, folder_id, title, made_by) select organisation_id, workspace_id, 'a_many' || n, type, folder_id, 'Many ' || n, made_by from artifact, generate_series(1, 250) n where id = $1`,
      [first],
    )
    await place.database.ask(
      `insert into "grant" (organisation_id, id, artifact_id, principal, role, made) select g.organisation_id, 'g_many' || n, 'a_many' || n, g.principal, 4, true from "grant" g, generate_series(1, 250) n where g.artifact_id = $1 and g.made`,
      [first],
    )
    const alone = idIn(await acme.boss.do('create', { type: 'folder', title: 'Nothing inside', in: acme.shared }))
    await bins(full)
    await bins(alone)
    await passes(31)
    faults.length = 0
    await office.care.clean()
    expect([
      await counted('artifact where folder_id = $1', [full]),
      await counted('folder where id = any ($1)', [[full, alone]]),
      faults,
    ]).toEqual([0, 0, []])
  })
  it('T17 empties the bin of what an undo put there, and closes old drafts that nobody asked to close', async () => {
    const folder = await acme.boss.do('create', { type: 'folder', title: 'Taken back', in: acme.shared }),
      made = await acme.boss.do('create', { type: 'document', title: 'Taken back', in: acme.shared })
    await acme.boss.do('undo', { of: [idIn(folder, 'change')] })
    good(
      await acme.boss.approve(
        await acme.boss.send('undo', { of: [idIn(made, 'change')], changeId: acme.boss.changeId() }),
      ),
    )
    await place.database.ask(
      "insert into draft (organisation_id, id, made_by, session_id, why) select organisation_id, 'd_old', person_id, id, 'undo' from session limit 1",
    )
    expect(await counted('artifact where id = $1 and gone', [idIn(made)])).toBe(1)
    await passes(31)
    await office.care.clean()
    expect([
      await counted('artifact where id = $1', [idIn(made)]),
      await counted('folder where id = $1', [idIn(folder)]),
      await counted("draft where id = 'd_old' and state = 'closed'"),
    ]).toEqual([0, 0, 1])
  })
  it('E07 cleans an organisation in which somebody was asked to approve something long ago', async () => {
    const id = await acme.boss.note('Asked long ago', ['x'], acme.shared),
      agent = await agentOf(acme.boss),
      asked = await agent.do('delete', { id })
    const { request } =
      (
        await place.database.ask('select request_id as request from approval where id = $1', [
          idIn(asked, 'approvalUrl').split('/').at(-1),
        ])
      )[0] ?? {}
    const unneeded = `q_${randomBytes(4).toString('hex')}`
    await place.database.ask(
      'insert into request (organisation_id, id, session_id, person_id) select organisation_id, $1, session_id, person_id from request where id = $2',
      [unneeded, request],
    )
    await passes(31)
    faults.length = 0
    await office.care.clean()
    expect([
      faults,
      await counted('request where id = $1', [request]),
      await counted('request where id = $1', [unneeded]),
    ]).toEqual([[], 1, 0])
    expect(numberIn(await acme.boss.read(id))).toBe(1)
  })
  it('V04 lets the cleaning see every row that points to something it may delete', async () => {
    expect(
      await place.database
        .ask(`select distinct c.conrelid::regclass::text as from_table, p.polname::text as policy, c.confrelid::regclass::text as to_table from pg_constraint c join pg_policy p on p.polrelid = c.conrelid
      where c.contype = 'f' and has_table_privilege('office_work', c.confrelid, 'delete') and exists (select from unnest(p.polroles) r where r = 0 or pg_has_role('office_work', r, 'usage'))
      and p.polcmd in ('*', 'r') and pg_get_expr(p.polqual, p.polrelid) ~ '(me|my_session)\\(\\)'`),
    ).toEqual([])
  })
})
