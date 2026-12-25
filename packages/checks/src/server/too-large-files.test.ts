import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, refuse } from '@office/core'
import { fileWorkers, joinedTypes, type Office } from '@office/server'
import {
  whomOf,
  company,
  good,
  idIn,
  joins,
  makePlace,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const workers = () => fileWorkers(fontFolder, () => undefined, { seconds: 300, secondsToStart: 300 })

describe('a file that is too large for this server', () => {
  let place: Place, first: Office, small: Office, acme: Company, ben: Caller, boss: Caller, id: string
  beforeAll(async () => {
    place = await makePlace()
    const types = await joinedTypes(fontFolder)
    first = openOffice(place, { types, workshop: workers() })
    acme = await company(first, 'acme')
    ben = await joins(first, acme, 'ben')
    id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'All orders', in: acme.shared }))
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Orders'], [12]] }])
    const inner = workers(),
      run: typeof inner.run = async (name, takes, whose) => {
        const isForAViewer = String(name) === 'read' && JSON.stringify(takes).includes('"role":"viewer"')
        return isForAViewer || String(name) === 'write'
          ? refuse('too_large', 'This needs more memory than a worker has')
          : inner.run(name, takes, whose)
      }
    small = openOffice(place, {
      types,
      server: 'small',
      memoryForFiles: { largest: 1 },
      workshop: { run, close: inner.close },
    })
    boss = acme.boss.on(small)
  }, 300_000)
  afterAll(async () => {
    await first.close()
    await small.close()
    await place.drop()
  })
  const gives = (what: string, to: string) => ({ id: what, change: { kind: 'give', to, role: 'viewer' } })
  const lastly = async () => (await boss.read(id, { place: 'Sheet1!A1:A2' }))['cells']

  it('T14 refuses to change, share, move or copy it at once when it was changed here, and says what still works [cap:WORK-H1]', async () => {
    const other = good(await small.settings.addWorkspace(boss.key, 'Other', 'UTC')).id
    const changed = await boss.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1]] }]),
      shared = await boss.send('share', { ...gives(id, whomOf(acme, 'ben')), changeId: boss.changeId() }),
      moved = await boss.send('share', { id, change: { kind: 'move', to: other }, changeId: boss.changeId() }),
      copied = await boss.send('download', { id, format: 'office' })
    for (const answer of [changed, shared, moved])
      expect(answer).toMatchObject({ refused: 'too_large', message: saying('upload it into a workspace') })
    for (const answer of [changed, shared, moved, copied])
      expect(answer).toMatchObject({ refused: 'too_large', message: saying('download it as it was uploaded') })
    expect(await lastly()).toMatchObject([[{ value: 'Orders' }], [{ value: 12 }]])
  }, 120_000)
  it('T14 T09 shares and moves it as it arrived, but not a copy, which can hold what its new readers may not see [cap:WORK-H1]', async () => {
    const { shared } = acme,
      makes = async (more: object) =>
        idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Arrived', in: shared, ...more })),
      arrived = await makes({}),
      copy = await makes({ from: id }),
      other = good(await small.settings.addWorkspace(boss.key, 'Third', 'UTC')).id
    expect(await ben.send('fetch', { id: arrived, what: 'outline' })).toMatchObject({ refused: 'not_found' })
    good(await boss.approve(await boss.do('share', gives(arrived, whomOf(acme, 'ben')))))
    expect(isRefusal(await ben.send('fetch', { id: arrived, what: 'outline' }))).toBe(false)
    good(await boss.approve(await boss.do('share', { id: arrived, change: { kind: 'move', to: other } })))
    expect(await boss.send('share', { ...gives(copy, whomOf(acme, 'ben')), changeId: boss.changeId() })).toMatchObject({
      refused: 'too_large',
    })
    good(await acme.boss.approve(await acme.boss.do('share', { id: copy, change: { kind: 'restrict', on: false } })))
    expect(
      await boss.send('share', { ...gives(shared, whomOf(acme, 'ben')), changeId: boss.changeId() }),
    ).toMatchObject({
      refused: 'too_large',
      message: saying('"Arrived"'),
    })
  }, 120_000)
  it('T14 tells a viewer who can read it when it is too large to be shown to them [cap:WORK-H1]', async () => {
    const theirs = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Shared orders', in: acme.shared }))
    await acme.boss.edit(theirs, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Orders']] }])
    good(await acme.boss.approve(await acme.boss.do('share', gives(theirs, whomOf(acme, 'ben')))))
    expect(await ben.on(small).send('fetch', { id: theirs, what: 'content', place: 'Sheet1!A1' })).toMatchObject({
      refused: 'too_large',
      message: saying('role editor'),
    })
    expect(isRefusal(await boss.send('fetch', { id: theirs, what: 'content', place: 'Sheet1!A1' }))).toBe(false)
  }, 120_000)
  it('T14 T09 brings a copy back after a question when new readers came, as nobody can look into it [cap:WORK-H1]', async () => {
    const space = good(await small.settings.addWorkspace(boss.key, 'Copies', 'UTC')).id,
      copy = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Copy', from: id, in: space }))
    good(await acme.boss.approve(await acme.boss.do('share', { id: copy, change: { kind: 'restrict', on: false } })))
    good(await boss.approve(await boss.do('delete', { id: copy })))
    good(await boss.approve(await boss.do('share', gives(space, whomOf(acme, 'ben')))))
    const back = await boss.do('restore', { id: copy, baseRevision: 0 })
    expect(back).toMatchObject({ status: 'waiting_for_approval' })
    good(await boss.approve(back))
    expect(isRefusal(await ben.send('fetch', { id: copy, what: 'outline' }))).toBe(false)
  }, 120_000)
  it('T14 brings it back from the bin [cap:WORK-H1]', async () => {
    good(await boss.approve(await boss.do('delete', { id })))
    expect(await boss.send('download', { id, format: 'original' })).toMatchObject({ refused: 'deleted' })
    expect(await boss.do('restore', { id, baseRevision: 1 })).toMatchObject({ status: 'done' })
    expect(await lastly()).toMatchObject([[{ value: 'Orders' }], [{ value: 12 }]])
  }, 120_000)
})
