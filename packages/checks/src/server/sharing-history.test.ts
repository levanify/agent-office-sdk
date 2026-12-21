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
