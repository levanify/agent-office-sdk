import { textOfBytes, unpackFiles } from '@office/ooxml'
import { fileWorkers, joinedTypes, type Office } from '@office/server'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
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
} from './test-office.ts'
import { Schema } from 'effect'
import { giving } from '@office/core'

const fonts = new URL('../../../draw/fonts/', import.meta.url)
async function team() {
  const place = await makePlace(),
    types = await joinedTypes(fonts),
    probe = openOffice(place, { types }),
    { port } = await probe.listen({ port: 0 })
  await probe.close()
  const origin = `http://127.0.0.1:${port}`,
    start = async (): Promise<Office> => {
      const office = openOffice(place, {
        types,
        origin,
        workshop: fileWorkers(fonts, () => undefined, { seconds: 300, secondsToStart: 300 }),
      })
      await office.listen({ port })
      return office
    }
  let office = await start()
  const acme = await company(office, 'acme'),
    mia = await joins(office, acme, 'mia', 'editor'),
    source = await sheetWith(
      acme.boss,
      'Pipeline',
      [
        ['Team', 'Size', 'Double'],
        ['East', 10, '=B2*2'],
        ['Both', 8, '=B3*2'],
        ['West', 7, '=B4*2'],
      ],
      acme.shared,
    )
  await acme.boss.edit(source, [{ edit: 'setTable', name: 'Orders', range: 'Sheet1!A1:C4' }])
  const bytes = await given(acme.boss, source),
    id = await importCopy(acme.boss, source, 'xlsx', bytes, acme.shared)
  return {
    acme,
    mia,
    origin,
    bytes,
    id,
    restart: async () => {
      await office.close()
      office = await start()
      const boss = acme.boss.on(office),
        back = await comesBack(office, acme, 'mia')
      if (back === undefined) throw new Error('Could not sign back in')
      return { boss, mia: back }
    },
    close: async () => {
      await office.close()
      await place.drop()
    },
  }
}
const command = (who: Caller, id: string, value: Readonly<Record<string, unknown>>, changeId = who.changeId()) =>
  who.send('session', { id, changeId, command: value })
const copyMark = 'docProps/custom.xml'
const contentOf = (bytes: Uint8Array) =>
  new Map(
    [...unpackFiles(bytes)].filter(([path]) => path !== copyMark).map(([path, part]) => [path, textOfBytes(part)]),
  )
const textIn = (bytes: Uint8Array): string => [...unpackFiles(bytes).values()].map(textOfBytes).join('\n')

it('E01 F05 follows a selection in an imported workbook through undo and redo and never stores or downloads it [cap:SH-63]', async () => {
  const files = await team()
  try {
    const { acme, mia, origin, bytes, id } = files,
      { boss } = acme,
      agent = await agentOf(mia),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin),
      joined = good(
        await command(http, id, {
          action: 'join',
          selection: 'Sheet1!B3',
          baseRevision: numberIn(await http.read(id)),
        }),
      ),
      session = idIn(joined, 'session'),
      selected = async (who: Caller) => good(await command(who, id, { action: 'observe', session }))['selection']
    expect(contentOf(await given(boss, id))).toEqual(contentOf(bytes))
    const inserted = await boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', count: 2 }])
    expect(await selected(mcp)).toBe('Sheet1!B5')
    const undone = await boss.do('undo', { of: [idIn(inserted, 'change')] })
    expect(await selected(http)).toBe('Sheet1!B3')
    await boss.do('undo', { of: [idIn(undone, 'change')] })
    expect(await selected(mcp)).toBe('Sheet1!B5')
    const history = await boss.read(id, { what: 'history' })
    expect(JSON.stringify(history)).not.toContain(session)

    const shared = await given(boss, id)
    expect(textIn(shared)).not.toContain(session)
    expect(textIn(shared)).not.toContain('mia')
    const copy = await importCopy(boss, id, 'xlsx', shared, acme.shared),
      joinedCopy = good(
        await command(boss, copy, {
          action: 'join',
          selection: 'Sheet1!A1',
          baseRevision: numberIn(await boss.read(copy)),
        }),
      )
    expect(JSON.stringify(joinedCopy)).not.toContain('mia')

    const revision = numberIn(await boss.read(id)),
      later = await files.restart(),
      returned = await agentOf(later.mia)
    expect(await command(returned, id, { action: 'observe', session })).toHaveProperty('refused', 'not_allowed')
    expect(numberIn(await later.boss.read(id))).toBe(revision)
    expect(await cellsIn(later.boss, id, 'Sheet1!A5:C5')).toEqual([['Both', 8, 16]])
  } finally {
    await files.close()
  }
}, 120_000)

it('S13 F05 keeps each person’s filter on an imported table private and out of every download [cap:SH-22]', async () => {
  const files = await team()
  try {
    const { acme, mia, bytes, id } = files,
      { boss } = acme,
      action = 'spreadsheet.filterView',
      inspect = async (who: Caller, file = id) => good(await command(who, file, { action, step: 'inspect' })),
      choose = (region: string) => ({ name: 'Mine', columns: [{ column: 'Team', values: [region, 'Both'] }] })
    for (const [who, region] of [
      [mia, 'West'],
      [boss, 'East'],
    ] as const) {
      const first = await inspect(who)
      expect(first).toMatchObject({ screen: { views: [] } })
      good(
        await command(who, id, {
          action,
          step: 'save',
          session: idIn(first, 'session'),
          sequence: 1,
          revision: numberIn(await who.read(id)),
          place: 'Orders',
          view: choose(region),
        }),
      )
      expect(contentOf(await given(who, id))).toEqual(contentOf(bytes))
    }
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B4', values: [[9]] }])
    const left = await given(mia, id)
    expect(textIn(left)).not.toMatch(/Mine|hidden="1"|<filterColumn/)
    const copy = await importCopy(mia, id, 'xlsx', left, acme.shared)
    expect(await inspect(mia, copy)).toMatchObject({ screen: { views: [] } })
    expect(await cellsIn(boss, copy, 'Orders')).toEqual(await cellsIn(boss, id, 'Orders'))
    const later = await files.restart()
    expect(await inspect(later.mia)).toMatchObject({ screen: { views: [{ view: choose('West') }] } })
    expect(await inspect(later.boss)).toMatchObject({ screen: { views: [{ view: choose('East') }] } })
  } finally {
    await files.close()
  }
}, 120_000)

const Entry = giving({
  by: Schema.optional(Schema.String),
  what: Schema.optional(Schema.Unknown),
  cellChange: Schema.optional(Schema.Unknown),
})
it('S12 F05 names who uploaded an imported value and who changed it, and leaves both out of a download [cap:SH-68]', async () => {
  const files = await team()
  try {
    const { acme, mia, id } = files,
      { boss } = acme,
      query = { what: 'history', place: 'Sheet1!B2' },
      changes = async (who: Caller, file: string, place = query.place) =>
        listIn(await who.read(file, { ...query, place }), 'changes', Entry)
    const uploaded = await changes(mia, id)
    expect(uploaded).toEqual([])
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[31]] }])
    expect(await changes(boss, id)).toMatchObject([
      { by: 'mia', cellChange: { place: 'Sheet1!B2', before: { value: 10 }, after: { value: 31 } } },
    ])
    expect(await changes(boss, id, 'Sheet1!C2')).toMatchObject([
      { by: 'mia', cellChange: { before: { value: 20 }, after: { value: 62, formula: '=B2*2' } } },
    ])
    expect(await changes(boss, id, 'Sheet1!B3')).toEqual([])
    const left = await given(boss, id)
    expect(textIn(left)).not.toContain('mia')
    const copy = await importCopy(boss, id, 'xlsx', left, acme.shared)
    expect(await cellsIn(mia, copy, 'Sheet1!B2:C2')).toEqual([[31, 62]])
    expect(await changes(mia, copy)).toEqual([])
    const later = await files.restart()
    expect(await changes(later.boss, id)).toMatchObject([{ by: 'mia' }])
  } finally {
    await files.close()
  }
}, 120_000)
