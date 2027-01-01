import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { actions, isRefusal, type ActionName } from '@office/core'
import { joinedTypes, type Office, type Reply } from '@office/server'
import { fontFolder } from '../access/office-with-real-files.ts'
import { notes } from './notes-served.ts'
import { Schema } from 'effect'
import {
  agentOf,
  comesBack,
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

type Input = Readonly<Record<string, unknown>>
describe('a call that arrives again', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, {
      types: [notes, ...(await joinedTypes(fontFolder)).filter((type) => type.name === 'deck')],
    })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const twice = async (
    who: Caller,
    name: ActionName,
    input: Input,
  ): Promise<{ readonly first: Reply; readonly second: Reply }> => {
    const whole = { changeId: who.changeId(), ...input },
      first = await who.do(name, whole)
    return { first, second: await who.do(name, whole) }
  }
  const passes = async (days: number): Promise<void> => {
    for (const [table, columns] of Object.entries({
      request: ['started_at'],
      look: ['at'],
      sent: ['at'],
      job: ['due_at', 'done_at'],
      upload: ['ends_at', 'arrived_at'],
      snapshot: ['at'],
    }))
      for (const c of columns)
        await place.database.ask(`update ${table} set ${c} = ${c} - make_interval(days => $1)`, [days])
  }
  const looked = async (who: Caller, id: string): Promise<Input> => {
    const look = await who.read(id)
    return { id, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
  }
  const without = (reply: Reply, ...fields: readonly string[]): Reply =>
    Object.fromEntries(Object.entries(reply).filter(([name]) => !fields.includes(name)))
  type Writing = { [Name in ActionName]: (typeof actions)[Name]['kind'] extends 'reads' ? never : Name }[ActionName]
  const tries: Readonly<Record<Writing, Readonly<Record<string, () => Promise<Input>>>>> = {
    session: {
      'an authorized show': async () => ({
        id: idIn(await acme.boss.do('create', { type: 'deck', title: 'Show' })),
        command: { action: 'start', allowControl: true, screen: { slide: 'one', black: false } },
      }),
    },
    create: {
      'a file': () => Promise.resolve({ type: 'document', title: 'One', in: acme.shared }),
      'a folder': () => Promise.resolve({ type: 'folder', title: 'Models', in: acme.shared }),
      'a copy': async () => ({
        type: 'document',
        title: 'Copy',
        from: await acme.boss.note('To copy', ['x'], acme.shared),
      }),
    },
    edit: {
      'a file': async () => ({
        ...(await looked(acme.boss, await acme.boss.note('Edited', ['x'], acme.shared))),
        edits: [{ edit: 'setLine', at: 'L1', to: { text: 'y' } }],
      }),
      'a file, after what was read has moved': async () => {
        const source = await acme.boss.note('Source', [1], acme.shared),
          id = await acme.boss.note('Target', ['x'], acme.shared),
          look = await acme.boss.read(source),
          request = idIn(look, 'request')
        const other = await acme.boss.do('fetch', { id, what: 'content', request, seen: [idIn(look, 'seen')] })
        await acme.boss.edit(source, [{ edit: 'setLine', at: 'L1', to: { number: 2 } }])
        return {
          id,
          request,
          seen: [idIn(other, 'seen')],
          reliedOn: [idIn(other, 'seen')],
          baseRevision: 1,
          edits: [{ edit: 'setLine', at: 'L1', to: { text: 'y' } }],
        }
      },
      'the name of a file': async () => ({
        ...(await looked(acme.boss, await acme.boss.note('Badly named', ['x'], acme.shared))),
        edits: [{ edit: 'rename', title: 'Well named' }],
      }),
      'a draft': async () => ({
        ...(await looked(acme.boss, await acme.boss.note('Drafted', ['x'], acme.shared))),
        draft: 'new',
        edits: [{ edit: 'setLine', at: 'L1', to: { text: 'y' } }],
      }),
      'a workspace': async () => {
        const look = await acme.boss.do('fetch', { id: acme.shared, what: 'items' })
        return {
          id: acme.shared,
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: numberIn(look),
          edits: [{ edit: 'addFolder', name: 'From an agent', as: 'mine' }],
        }
      },
    },
    undo: {
      'a change': async () => ({
        of: [
          idIn(
            await acme.boss.edit(await acme.boss.note('Undone', [], acme.shared), [
              { edit: 'insertLine', after: 'start', line: { text: 'x' } },
            ]),
            'change',
          ),
        ],
      }),
      'a creation, which a person confirms': async () => ({
        of: [idIn(await acme.boss.do('create', { type: 'document', title: 'Made', in: acme.shared }), 'change')],
      }),
    },
    restore: {
      'an earlier version': async () => ({
        id: await acme.boss.note('Older', ['x'], acme.shared),
        revision: 0,
        baseRevision: 1,
      }),
      'a file from the bin': async () => {
        const id = await acme.boss.note('Binned', ['x'], acme.shared)
        good(await acme.boss.approve(await acme.boss.send('delete', { id, changeId: acme.boss.changeId() })))
        return { id, baseRevision: 0 }
      },
    },
    delete: {
      'a file, which a person confirms': async () => ({ id: await acme.boss.note('Going', ['x'], acme.shared) }),
    },
    share: {
      'a file, which a person confirms': async () => ({
        id: await acme.boss.note('Shared', ['x'], acme.shared),
        change: { kind: 'restrict', on: true },
      }),
    },
    decide: {
      yes: async () => {
        const id = idIn(
          await acme.boss.do('delete', { id: await acme.boss.note('Agreed', ['x'], acme.shared) }),
          'approvalUrl',
        )
          .split('/')
          .at(-1)
        return { id, decisions: [{ item: id, choice: 'approve' }] }
      },
    },
    merge: {
      'a draft': async () => {
        const id = await acme.boss.note('Merged', ['x'], acme.shared)
        return {
          id,
          draft: idIn(
            await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'y' } }], { draft: 'new' }),
            'draft',
          ),
          baseRevision: 1,
        }
      },
    },
    upload: { 'a file': () => Promise.resolve({ name: 'a.notes', size: 1 }) },
  }

  const Writes = Schema.Literals([
      'create',
      'edit',
      'undo',
      'restore',
      'delete',
      'share',
      'decide',
      'merge',
      'upload',
      'session',
    ]),
    all = Object.keys(tries)
      .map((name) => Schema.decodeUnknownSync(Writes)(name))
      .flatMap((name) => Object.entries(tries[name]).map(([what, input]) => ({ name, what, input })))
  it.each(all)('T21 gives the same answer when asked twice: $name $what', async ({ name, input }) => {
    const { first, second } = await twice(acme.boss, name, await input()),
      differs = name === 'upload' ? ['seen', 'url', 'expires'] : ['seen']
    expect(without(second, ...differs)).toEqual(without(first, ...differs))
  })
  it('T21 takes back what was made, with the request of the answer that arrived', async () => {
    const { second } = await twice(acme.boss, 'create', { type: 'document', title: 'Lost answer', in: acme.shared })
    good(
      await acme.boss.approve(
        await acme.boss.send('undo', { of: [idIn(second, 'request')], changeId: acme.boss.changeId() }),
      ),
    )
    expect(await place.database.ask('select gone from artifact where id = $1', [idIn(second)])).toEqual([
      { gone: true },
    ])
  })
  it('T21 does nothing twice a year later, also from another session, and still says which request it was', async () => {
    const changeId = acme.boss.changeId(),
      input = { type: 'document', title: 'A year ago', in: acme.shared, changeId },
      first = await acme.boss.do('create', input)
    const upload = { name: 'old.notes', size: 1, changeId: acme.boss.changeId() },
      announced = await acme.boss.do('upload', upload)
    await passes(366)
    await office.care.clean()
    const fresh = openOffice(place, { server: 'a year later' }),
      again = await comesBack(fresh, acme, 'boss')
    if (again === undefined) throw new Error('The boss is gone')
    expect(without(await again.do('create', input), 'seen')).toEqual(without(first, 'seen'))
    expect(await again.send('create', { ...input, title: 'Something else' })).toMatchObject({ refused: 'invalid' })
    expect(await again.send('upload', upload)).toMatchObject({ refused: 'not_found' })
    expect(
      await place.database.ask('select count(*)::int as n from upload where id = $1', [idIn(announced, 'uploadId')]),
    ).toEqual([{ n: 0 }])
    const { items } = {
      items: listIn(
        await again.do('fetch', { id: acme.shared, what: 'items', limit: 500 }),
        'items',
        Schema.Struct({ title: Schema.String }),
      ),
    }
    expect(items.filter((i) => i.title === 'A year ago')).toHaveLength(1)
    await fresh.close()
  })
  it('T21 keeps apart two people who use the same ID, and gives no old answer to somebody who lost access', async () => {
    const ada = await joins(office, acme, 'ada', 'editor'),
      agent = await agentOf(ada),
      id = await acme.boss.note('Private soon', ['x'], acme.shared),
      changeId = acme.boss.changeId()
    const input = {
      ...(await looked(agent, id)),
      edits: [{ edit: 'setLine', at: 'L1', to: { text: 'secret' } }],
      changeId,
    }
    expect(isRefusal(await agent.send('edit', input))).toBe(false)
    expect(
      idIn(await acme.boss.do('create', { type: 'document', title: 'Same ID', in: acme.shared, changeId })),
    ).not.toBe(id)
    good(
      await acme.boss.approve(
        await acme.boss.send('share', { id, change: { kind: 'restrict', on: true }, changeId: acme.boss.changeId() }),
      ),
    )
    expect(await agent.send('edit', input)).toMatchObject({ refused: 'not_found' })
  })
  it('T21 keeps little for good', async () => {
    await place.database.ask(
      `update sent set did = jsonb_set(did, '{body,notes}', '["A long list of what we could not read"]'), at = now() - interval '91 days' where did ? 'body'`,
    )
    await office.care.clean()
    expect(
      await place.database.ask(
        "select count(*)::int as n from sent where did #> '{body,notes}' is not null or length(did::text) > 600",
      ),
    ).toEqual([{ n: 0 }])
  })
})
