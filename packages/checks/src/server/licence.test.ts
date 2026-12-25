import { generateKeyPairSync, sign, type KeyObject } from 'node:crypto'
import { readLicence, type Licence, type Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { changing, LivePerson, puts } from './live-person.ts'
import {
  headersOf,
  agentOf,
  anyText,
  company,
  good,
  idIn,
  joins,
  makePlace,
  numberIn,
  openOffice,
  saying,
  whomOf,
  type Company,
  type Place,
} from './test-office.ts'

const day = 86_400_000,
  ours = generateKeyPairSync('ed25519'),
  others = generateKeyPairSync('ed25519')
const openKey = ours.publicKey.export({ type: 'spki', format: 'pem' }).toString()
const coded = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url'),
  first = { id: 'l1', customer: 'Acme', issued: '2027-01-01T00:00:00.000Z', lastDay: '2027-06-30' }
function signed(
  claims: Readonly<Record<string, unknown>>,
  key: KeyObject = ours.privateKey,
  typ = 'office-licence',
): string {
  const text = `${coded({ alg: 'EdDSA', typ })}.${coded({ ...first, ...claims })}`
  return `${text}.${sign(null, Buffer.from(text), key).toString('base64url')}`
}

describe('V03 a licence file', () => {
  it('V03 is read as it was signed, also after an email has broken its line', async () => {
    const file = signed({})
    expect(await readLicence(`${file.slice(0, 60)}\n  ${file.slice(60)}\n`, openKey)).toEqual(first)
  })
  it('V03 is refused when it was changed, signed by somebody else, or is something else', async () => {
    const file = signed({}),
      [head = '', , signature = ''] = file.split('.'),
      longer = coded({ ...first, lastDay: '2099-06-30' })
    for (const wrong of [
      `${head}.${longer}.${signature}`,
      signed({}, others.privateKey),
      signed({}, ours.privateKey, 'JWT'),
      signed({ lastDay: 'soon' }),
      'hello',
      '',
    ])
      expect(await readLicence(wrong, openKey)).toMatchObject({ refused: 'invalid' })
    expect(await readLicence(file, 'hello')).toMatchObject({ refused: 'unsupported' })
  })
})

describe('V03 a server with a licence', () => {
  const clock = { now: new Date('2027-06-20T09:00:00Z') },
    people = new Map<string, Company>()
  let place: Place, licence: Licence
  const open = async (its = licence): Promise<Office> => {
    const office = openOffice(place, { licence: its, now: () => clock.now })
    await office.listen({ port: 0 })
    return office
  }
  const acme = (): Company => {
    const its = people.get('acme')
    if (its === undefined) throw new Error('The company comes first')
    return its
  }
  const goesLive = (office: Office, key: string, artifact: string): LivePerson => {
    const person = new LivePerson((hear) => {
      const connection = office.rooms.connect({ send: hear, close: () => undefined })
      return {
        send: (text) => {
          connection.said(text)
        },
        leave: () => {
          connection.end()
        },
      }
    })
    void office.rooms.tickets.keep(key).then((ticket) => {
      person.say({ kind: 'hello', id: artifact, ticket })
    })
    return person
  }
  const passes = async (office: Office, hours: number): Promise<void> => {
    for (let i = 0; i <= hours; i++) {
      await office.licence?.keepTime()
      if (i < hours) clock.now = new Date(clock.now.getTime() + 3_600_000)
    }
  }
  beforeAll(async () => {
    place = await makePlace()
    licence = good(await readLicence(signed({}), openKey))
  })
  afterAll(() => place.drop())

  it('V03 warns the administrator in the last 30 days, tells nobody else, and goes on working', async () => {
    const office = await open()
    people.set('acme', await company(office, 'acme'))
    const its = acme().boss.on(office),
      id = await its.note('Plan', ['one'], acme().shared)
    expect(await its.lines(id)).toEqual(['one'])
    expect(office.licence?.notice(true)).toContain('goes until 30 June 2027')
    expect(office.licence?.notice(false)).toBeUndefined()
    const { port } = await office.listen({ port: 0 }),
      me = async (key: string): Promise<unknown> =>
        (await fetch(`http://127.0.0.1:${port}/v1/me`, { headers: headersOf(key) })).json()
    expect(await me(its.key)).toMatchObject({ notice: saying('goes until 30 June 2027') })
    expect(await me((await joins(office, acme(), 'ben', 'editor')).key)).not.toHaveProperty('notice')
    await office.close()
  })
  it('V03 notices the end while it runs, and stops every way of changing a file and no other', async () => {
    const office = await open(),
      its = acme().boss.on(office),
      id = await its.note('Report', ['one', 'two'], acme().shared),
      agent = await agentOf(its),
      live = goesLive(office, its.key, id)
    const { revision } = await live.next('welcome'),
      sentBefore = {
        id,
        changeId: its.changeId(),
        baseRevision: revision,
        edits: [{ edit: 'setLine', at: 'L1', to: { text: 'in time' } }],
        request: idIn(await its.read(id), 'request'),
      }
    const look = await its.do('fetch', { id, what: 'outline' }),
      whole = { ...sentBefore, request: idIn(look, 'request'), seen: [idIn(look, 'seen')] },
      done = good(await its.send('edit', whole))
    await passes(office, 11 * 24 + 2)
    const again = await its.do('fetch', { id, what: 'outline' }),
      last = its.send('edit', {
        id,
        changeId: its.changeId(),
        baseRevision: numberIn(again),
        edits: [{ edit: 'setLine', at: 'L2', to: { text: 'just in time' } }],
        request: idIn(again, 'request'),
        seen: [idIn(again, 'seen')],
      })
    await passes(office, 2)
    expect(await last).toMatchObject({ status: 'done' })
    const refused = { refused: 'not_allowed', message: saying('ended on 30 June 2027') }
    expect(await its.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'late' } }])).toMatchObject(refused)
    expect(
      await agent.tryEdit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'late' } }], { draft: 'new' }),
    ).toMatchObject(refused)
    expect(await its.send('create', { type: 'document', title: 'New', changeId: its.changeId() })).toMatchObject(
      refused,
    )
    expect(await its.send('upload', { name: 'a.xlsx', size: 3, changeId: its.changeId() })).toMatchObject(refused)
    expect(await its.send('undo', { of: [idIn(done, 'change')], changeId: its.changeId() })).toMatchObject(refused)
    expect(
      await its.send('restore', { id, revision: 1, baseRevision: numberIn(done) + 1, changeId: its.changeId() }),
    ).toMatchObject(refused)
    live.say(changing(7, numberIn(done) + 1, [puts('nothing', 'late')]))
    expect(await live.next('refused')).toMatchObject({
      turn: 7,
      refused: 'not_allowed',
      message: saying('ended on 30 June 2027'),
    })
    expect(good(await its.send('edit', whole))).toMatchObject({
      change: idIn(done, 'change'),
      revision: numberIn(done),
    })
    expect(await its.lines(id)).toEqual(['in time', 'just in time'])
    expect(await its.do('download', { id, format: 'office' })).toMatchObject({ status: 'ready', url: anyText() })
    good(
      await its.approve(
        await its.send('share', {
          id: acme().shared,
          change: { kind: 'remove', from: whomOf(acme(), 'ben') },
          changeId: its.changeId(),
        }),
      ),
    )
    good(await its.approve(await its.send('delete', { id, changeId: its.changeId() })))
    good(await its.send('restore', { id, baseRevision: 0, changeId: its.changeId() }))
    expect(await its.lines(id)).toEqual(['in time', 'just in time'])
    await office.close()
  })
  it('V03 stays ended when the clock is set back, and goes on at once with a new file', async () => {
    clock.now = new Date('2027-05-01T09:00:00Z')
    const ended = await open()
    expect(
      await acme().boss.on(ended).send('create', { type: 'document', title: 'New', changeId: 'g1-back-1' }),
    ).toMatchObject({ refused: 'not_allowed' })
    expect(ended.licence?.notice(true)).toContain('Set the clock right')
    await ended.close()
    clock.now = new Date('2027-07-03T09:00:00Z')
    const renewed = await open(
      good(await readLicence(signed({ id: 'l2', issued: '2027-07-03T08:00:00.000Z', lastDay: '2028-06-30' }), openKey)),
    )
    good(await acme().boss.on(renewed).send('create', { type: 'document', title: 'New', changeId: 'g1-back-2' }))
    await renewed.close()
  })
  it('V03 gives a server that was off since before the end one last day, also over a restart', async () => {
    const next = good(
        await readLicence(signed({ id: 'l2', issued: '2027-07-03T08:00:00.000Z', lastDay: '2028-06-30' }), openKey),
      ),
      make = (office: Office, name: string) =>
        acme()
          .boss.on(office)
          .send('create', { type: 'document', title: name, changeId: `g1-${name}` })
    clock.now = new Date(Date.parse('2028-06-30T00:00:00Z') + 200 * day)
    const first = await open(next)
    good(await make(first, 'allowed'))
    expect(first.licence?.notice(true)).toContain('files can be changed for one more day')
    await passes(first, 20)
    await first.close()
    const second = await open(next)
    good(await make(second, 'still-allowed'))
    await passes(second, 5)
    expect(await make(second, 'too-late')).toMatchObject({ refused: 'not_allowed', message: saying('30 June 2028') })
    await second.close()
  })
  it('V03 checks nothing without a licence', async () => {
    const office = openOffice(place, { now: () => clock.now })
    good(await acme().boss.on(office).send('create', { type: 'document', title: 'Ours', changeId: 'g1-ours' }))
    expect(office.licence).toBeUndefined()
    await office.close()
  })
})
