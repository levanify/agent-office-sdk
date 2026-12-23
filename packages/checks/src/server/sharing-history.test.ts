import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, emailOf, good, idIn, joins, makePlace, openOffice } from './test-office.ts'

it('P07 records only approved sharing changes and the recovery of a last-owner departure [cap:ACTION-SHARE]', async () => {
  const place = await makePlace()
  let office = openOffice(place)
  try {
    const team = await company(office, 'local')
    const other = await company(office, 'other')
    const owner = await joins(office, team, 'pat', 'editor')
    const reader = await joins(office, team, 'lee')
    const successor = await joins(office, team, 'sam')
    const { boss } = team
    const who = async (key: string) => good(await office.settings.me(key)).person.id
    const actor = await who(owner.key),
      admin = await who(boss.key),
      grantee = await who(successor.key)
    const id = await owner.note('Private plan', ['Draft'], team.shared)
    const log = async () =>
      z
        .array(
          z.object({
            actor: z.string(),
            organisation: z.string(),
            target: z.string(),
            approval: z.string().nullable(),
            what: z.record(z.string(), z.unknown()),
            valid: z.boolean(),
          }),
        )
        .parse(
          await place.database.ask(
            'select c.organisation_id as organisation, c.about as target, c.person_id as actor, c.approval_id as approval, c.what, (c.at <= now() and c.at >= a.made_at and s.person_id = c.person_id) as valid from access_change c join session s on s.organisation_id = c.organisation_id and s.id = c.session_id cross join artifact a where a.id = $1 and c.about in ($1,$2) order by c.number',
            [id, actor],
          ),
        )
    const restrict = await owner.send('share', {
      id,
      changeId: owner.changeId(),
      change: { kind: 'restrict', on: true },
    })
    const keyOf = (input: Parameters<typeof owner.approve>[0]) => idIn(good(input), 'approvalUrl').split('/').at(-1)
    expect(await log()).toEqual([])
    good(await owner.approve(restrict))
    expect(await boss.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    const agent = await agentOf(owner)
    const to = emailOf(team, 'lee')
    const request = { id, changeId: agent.changeId(), change: { kind: 'give', to, role: 'viewer' } }
    const proposed = await agent.send('share', request)
    expect(proposed).toMatchObject({ status: 'waiting_for_approval' })
    expect(await log()).toHaveLength(1)
    good(await owner.approve(proposed))
    expect(await owner.approve(proposed)).toMatchObject({ refused: 'invalid' })
    expect(await reader.lines(id)).toEqual(['Draft'])
    const removal = await owner.send('share', { id, changeId: owner.changeId(), change: { kind: 'remove', from: to } })
    good(await owner.approve(removal))
    expect(await reader.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    expect(
      await owner.send('share', {
        id,
        changeId: owner.changeId(),
        change: { kind: 'remove', from: emailOf(team, 'pat') },
      }),
    ).toMatchObject({ refused: 'invalid' })
    expect(await log()).toHaveLength(3)
    good(await office.settings.removePerson(boss.key, actor))
    expect(good(await office.settings.ownerless(boss.key)).map((item) => item.id)).toContain(id)
    expect(good(await office.settings.ownerless(other.boss.key)).map((item) => item.id)).not.toContain(id)
    expect(await office.settings.giveOwner(other.boss.key, id, grantee)).toMatchObject({ refused: 'not_allowed' })
    expect(await office.settings.giveOwner(reader.key, id, grantee)).toMatchObject({ refused: 'not_allowed' })
    good(await office.settings.giveOwner(boss.key, id, grantee))
    expect(await office.settings.giveOwner(boss.key, id, admin)).toMatchObject({ refused: 'not_allowed' })
    expect(await successor.lines(id)).toEqual(['Draft'])
    expect(await boss.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    const common = { organisation: team.id, target: id, actor, valid: true }
    const expected = [
      { ...common, approval: keyOf(restrict), what: { kind: 'restrict', on: true } },
      { ...common, approval: keyOf(proposed), what: { kind: 'give', to, role: 'viewer' } },
      { ...common, approval: keyOf(removal), what: { kind: 'remove', from: to } },
      { ...common, target: actor, actor: admin, approval: null, what: { kind: 'left' } },
      { ...common, actor: admin, approval: null, what: { kind: 'give', to: grantee, role: 'owner' } },
    ]
    expect(await log()).toMatchObject(expected)
    await office.close()
    office = openOffice(place)
    expect(await successor.on(office).lines(id)).toEqual(['Draft'])
    expect(await log()).toMatchObject(expected)
  } finally {
    await office.close()
    await place.drop()
  }
}, 60000)

it('P07 attributes team, workspace role and file move records to the acting session [cap:ACTION-SHARE]', async () => {
  const place = await makePlace()
  const office = openOffice(place)
  try {
    const companyA = await company(office, 'first')
    const { boss } = companyA
    const user = await joins(office, companyA, 'member')
    const person = good(await office.settings.me(user.key)).person.id
    const actor = good(await office.settings.me(boss.key)).person.id
    const workspace = good(await office.settings.addWorkspace(boss.key, 'Review', 'UTC')).id
    const team = good(await office.settings.addTeam(boss.key, 'Readers')).id
    const file = await boss.note('Notes', ['Before'], companyA.shared)
    const share = async (id: string, change: Readonly<Record<string, unknown>>) => {
      const asked = await boss.send('share', { id, change, changeId: boss.changeId() })
      const approval = idIn(good(asked), 'approvalUrl').split('/').at(-1)
      good(await boss.approve(asked))
      return { target: id, approval, what: change }
    }
    const role = await share(workspace, { kind: 'give', to: team, role: 'viewer' })
    good(await office.settings.putInTeam(boss.key, team, person, true))
    expect(await user.send('fetch', { id: file })).toMatchObject({ refused: 'not_found' })
    const move = await share(file, { kind: 'move', to: workspace })
    expect(await user.lines(file)).toEqual(['Before'])
    expect(await user.tryEdit(file, [{ edit: 'rename', title: 'Forbidden' }])).toMatchObject({ refused: 'not_allowed' })
    const change = await share(workspace, { kind: 'give', to: team, role: 'editor' })
    await user.edit(file, [{ edit: 'rename', title: 'Allowed' }])
    good(await office.settings.putInTeam(boss.key, team, person, false))
    expect(await user.send('fetch', { id: file })).toMatchObject({ refused: 'not_found' })
    const remove = await share(workspace, { kind: 'remove', from: team })
    const rows = await place.database.ask(
      'select c.about as target, c.approval_id as approval, c.what, c.person_id as actor, c.organisation_id as tenant, (c.person_id=s.person_id and c.at<=now() and c.at>=lag(c.at,1,s.started_at) over (order by c.number)) as valid from access_change c join session s on c.session_id=s.id and c.organisation_id=s.organisation_id where c.about in ($1,$2,$3) order by c.number',
      [workspace, team, file],
    )
    expect(rows).toMatchObject(
      [
        role,
        { target: team, approval: null, what: { kind: 'joined', person } },
        move,
        change,
        { target: team, approval: null, what: { kind: 'left', person } },
        remove,
      ].map((item) => ({ ...item, actor, tenant: companyA.id, valid: true })),
    )
  } finally {
    await office.close()
    await place.drop()
  }
}, 60000)
