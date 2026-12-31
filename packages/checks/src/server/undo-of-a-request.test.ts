import { throughInterruptions } from './interruptions.ts'
import type { Office, Reply } from '@office/server'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { stopsAfter } from './breaking-wire.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import {
  agentOf,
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

interface Work {
  readonly request: string
  readonly files: readonly string[]
  readonly folder: string
}
const Item = Schema.Struct({ id: Schema.String, title: Schema.String })
describe('everything that one request did, taken back as one', () => {
  let place: Place, office: Office, acme: Company
  const quiet = { report: () => undefined }
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, quiet)
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const look = async (who: Caller, id: string, request: string | undefined): Promise<Reply> =>
    who.do('fetch', { id, what: 'outline', ...(request === undefined ? {} : { request }) })
  const writes = async (who: Caller, id: string, text: string, request?: string): Promise<Reply | Refusal> => {
    const basis = await look(who, id, request)
    return who.send('edit', {
      id,
      request: idIn(basis, 'request'),
      seen: [idIn(basis, 'seen')],
      baseRevision: numberIn(basis),
      edits: [{ edit: 'setLine', at: 'L1', to: { text } }],
      changeId: who.changeId(),
    })
  }
  const undoes = (who: Caller, of: string, changeId = who.changeId()) => who.send('undo', { of: [of], changeId })
  const nameOf = async (who: Caller, folder: string): Promise<string | undefined> => {
    const cursors = new Set<string>()
    let after: string | undefined
    for (;;) {
      const page = await who.do('fetch', { id: acme.shared, what: 'items', ...(after === undefined ? {} : { after }) })
      const item = listIn(page, 'items', Item).find((row) => row.id === folder)
      if (item !== undefined || page['next'] === undefined) return item?.title
      after = Schema.decodeUnknownSync(Schema.String)(page['next'])
      if (cursors.has(after)) throw new Error('The folder list repeated a cursor')
      cursors.add(after)
    }
  }
  const did = async (who: Caller, name: string): Promise<Work> => {
    const one = await who.note(`${name} one`, ['before'], acme.shared),
      two = await who.note(`${name} two`, ['before'], acme.shared),
      folder = idIn(await who.do('create', { type: 'folder', title: `${name} before`, in: acme.shared }))
    const request = idIn(good(await writes(who, one, 'after')), 'request')
    good(await writes(who, two, 'after', request))
    const items = await who.do('fetch', { id: acme.shared, what: 'items', request })
    good(
      await who.send('edit', {
        id: acme.shared,
        request,
        seen: [idIn(items, 'seen')],
        baseRevision: numberIn(items),
        edits: [{ edit: 'renameFolder', id: folder, name: `${name} after` }],
        changeId: who.changeId(),
      }),
    )
    return { request, files: [one, two], folder }
  }
  const stands = async (who: Caller, { files, folder }: Work): Promise<readonly (string | undefined)[]> => [
    ...(await Promise.all(files.map(async (id) => (await who.lines(id))[0]))),
    (await nameOf(who, folder))?.split(' ').at(-1),
  ]
  const before = ['before', 'before', 'before'],
    after = ['after', 'after', 'after']

  it('E20 takes back all or nothing wherever the server stops, and the same call again finishes it', async () => {
    const found = new Set<string>()
    const steps = await throughInterruptions(async (steps) => {
      const work = await did(acme.boss, `Stopped ${steps}`)
      return async () => {
        const wire = await stopsAfter(place.database.owner, steps),
          stops = openOffice(
            { ...place, database: { ...place.database, owner: wire.owner } },
            { ...quiet, server: `stops ${steps}` },
          ),
          changeId = acme.boss.changeId()
        await place.database.ask('update artifact set server_until = null where id = any($1)', [work.files])
        const first = await undoes(acme.boss.on(stops), work.request, changeId).catch((error: unknown) =>
          refuse('again', String(error)),
        )
        const whole = wire.breaks() === 0
        wire.mend()
        await stops.close()
        await wire.close()
        await place.database.ask('update artifact set server_until = null where id = any($1)', [work.files])
        const next = openOffice(place, { ...quiet, server: `next ${steps}` }),
          boss = acme.boss.on(next),
          left = await stands(boss, work)
        try {
          found.add(left.join(' '))
          if (!isRefusal(first)) expect(left).toEqual(before)
          expect(await undoes(boss, work.request, changeId), `stopped after ${steps} messages`).toMatchObject({
            status: 'done',
          })
          expect(await stands(boss, work), `stopped after ${steps} messages`).toEqual(before)
        } finally {
          await next.close()
        }
        return whole
      }
    })
    expect([...found].sort()).toEqual([after.join(' '), before.join(' ')])
    process.stdout.write('E20 undo' + ' checked ' + String(steps) + ' consecutive wire positions\n')
    expect(steps).toBeGreaterThan(10)
  }, 900_000)
  it('E20 takes it back once when two people ask at the same moment', async () => {
    const cleo = await joins(office, acme, 'cleo', 'editor'),
      agent = await agentOf(acme.boss)
    for (const other of [acme.boss, agent, cleo]) {
      const work = await did(acme.boss, `Twice by ${other.key.slice(-5)}`),
        both = await Promise.all([undoes(acme.boss, work.request), undoes(other, work.request)])
      expect(both.filter((r) => !isRefusal(r))).toHaveLength(1)
      expect(both.filter(isRefusal).map((r) => r.refused)).toEqual([expect.stringMatching(/^(invalid|changed_since)$/)])
      expect(await stands(acme.boss, work)).toEqual(before)
    }
  })
  it('E20 keeps apart two people who chose the same name for a request', async () => {
    const dora = await joins(office, acme, 'dora', 'editor'),
      name = 'q_monday',
      mine = await acme.boss.note('Mine', ['before'], acme.shared),
      hers = await dora.note('Hers', ['before'], acme.shared),
      both = async () => [await acme.boss.lines(mine), await acme.boss.lines(hers)]
    const named = async (who: Caller, id: string): Promise<string> => {
      const first = await who.send('fetch', { id, what: 'outline', request: name }),
        request = isRefusal(first) ? undefined : idIn(first, 'request')
      return idIn(good(await writes(who, id, 'after', request)), 'request')
    }
    const ours = await named(acme.boss, mine),
      theirs = await named(dora, hers)
    expect(ours).not.toBe(theirs)
    good(await undoes(acme.boss, ours))
    expect(await both()).toEqual([['before'], ['after']])
    expect(await undoes(dora, ours)).toMatchObject({ refused: 'invalid' })
    good(await undoes(dora, theirs))
    expect(await both()).toEqual([['before'], ['before']])
  })
  it('E20 takes a file along that joined in time, and lets no file join once the undo began', async () => {
    const late = await acme.boss.note('Late', ['before'], acme.shared),
      slow = await did(acme.boss, 'Slow edit'),
      joining = await pausedAfter(place, 'insert', 'change', `new.artifact_id = '${late}'`)
    const edit = writes(acme.boss, late, 'after', slow.request)
    await joining.reached()
    const whole = undoes(acme.boss, slow.request)
    await waitsOrEnds(place, whole)
    await joining.goOn()
    good(await edit)
    good(await whole)
    await joining.drop()
    expect([await stands(acme.boss, slow), await acme.boss.lines(late)]).toEqual([before, ['before']])
    const quick = await did(acme.boss, 'Slow undo'),
      [first] = quick.files,
      undoing = await pausedAfter(place, 'insert', 'change', `new.artifact_id = '${first ?? ''}'`),
      back = undoes(acme.boss, quick.request)
    await undoing.reached()
    const joins = writes(acme.boss, late, 'after', quick.request)
    await waitsOrEnds(place, joins)
    await undoing.goOn()
    good(await back)
    expect(await joins).toMatchObject({ refused: 'request_closed' })
    await undoing.drop()
    expect([await stands(acme.boss, quick), await acme.boss.lines(late)]).toEqual([before, ['before']])
  }, 900_000)

  it('E20 verifies both files and the restored folder past the first item page [cap:WORK-H4]', async () => {
    const who = acme.boss
    for (let i = 0; i < 100; i++) await who.do('create', { type: 'folder', title: 'Earlier ' + i, in: acme.shared })
    const work = await did(who, 'Zebra')
    good(await undoes(who, work.request))
    const page = await who.do('fetch', { id: acme.shared, what: 'items' })
    expect(listIn(page, 'items', Item).some((item) => item.id === work.folder)).toBe(false)
    const next = Schema.decodeUnknownSync(Schema.String)(page['next'])
    const later = await who.do('fetch', { id: acme.shared, what: 'items', after: next, limit: 500 })
    expect(listIn(later, 'items', Item)).toContainEqual({ id: work.folder, title: 'Zebra before' })
    expect(await stands(who, work)).toEqual(before)
  }, 60_000)
})
