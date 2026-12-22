import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { realOffice } from '../access/office-with-real-files.ts'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { goesLive } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const join = (selection = 'Sheet1!B1', baseRevision = 1) => ({ action: 'join', selection, baseRevision })
const observe = (session: string) => ({ action: 'observe', session })
const send = (who: Caller, id: string, command: Readonly<Record<string, unknown>>, changeId = who.changeId()) =>
  who.send('session', { id, changeId, command })
const start = async (who: Caller, id: string) => {
  const answer = await send(who, id, join())
  expect(isRefusal(answer) ? answer.refused : answer['status']).toBe('selecting')
  return idIn(good(answer), 'session')
}
it('E01 T12 shares a stable cell over HTTP and MCP while both editors change other cells and insert axes [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, origin, acme } = files
    const id = await sheetWith(boss, 'Plan', [[1, 2]], acme.shared)
    const live = goesLive(office, boss, id, 1)
    try {
      await live.next('welcome')
      const agent = await agentOf(mia)
      const http = overHttp(agent, origin).caller
      const mcp = overMcp(agent, origin)
      const change = http.changeId()
      const joined = await send(http, id, join(), change)
      expect(isRefusal(joined) ? joined.refused : joined['status']).toBe('selecting')
      const session = idIn(good(joined), 'session')
      expect(joined).toMatchObject({ selection: 'Sheet1!B1', sequence: 1, revision: 1 })
      expect(await send(mcp, id, join(), change)).toMatchObject({ session, sequence: 1 })
      const people = (await live.next('people')).people
      const agentAt = people.find((p) => p.place !== undefined)
      expect(agentAt?.name).toContain('mia')
      expect(agentAt?.place).toBeDefined()
      expect(JSON.stringify(people)).not.toContain(session)
      const write = async (who: Caller, at: string, n: number) =>
        who.edit(id, [{ edit: 'setCells', at: 'Sheet1!' + at, values: [[n]] }], { baseRevision: 1 })
      await Promise.all([write(boss, 'C1', 3), write(mia, 'D1', 4)])
      await boss.edit(id, [
        { edit: 'insertRows', before: 'Sheet1!1', count: 1 },
        { edit: 'insertColumns', before: 'Sheet1!A', count: 1 },
      ])
      expect(await cellsIn(boss, id, 'Sheet1!B2:E2')).toEqual([[1, 2, 3, 4]])
      const moved = await send(mcp, id, observe(session))
      expect(moved).toMatchObject({ status: 'selecting', selection: 'Sheet1!C2', sequence: 1, revision: 4 })
      expect(JSON.stringify(moved)).not.toContain(agentAt?.connection ?? 'missing connection')
      const select = { action: 'select', session, sequence: 1, selection: 'Sheet1!D2:E2', baseRevision: 4 }
      expect(await send(http, id, { ...select, baseRevision: 1 })).toHaveProperty('refused', 'changed_since')
      expect(await send(mcp, id, select)).toMatchObject({ sequence: 2, selection: 'Sheet1!D2:E2', revision: 4 })
      expect(await send(http, id, select)).toHaveProperty('refused', 'changed_since')
      expect((await live.next('people')).people.find((p) => p.connection === agentAt?.connection)?.place).not.toBe(
        agentAt?.place,
      )
      const leave = { action: 'leave', session, sequence: 2 }
      const closing = http.changeId()
      expect(await send(http, id, leave, closing)).toMatchObject({ status: 'left', sequence: 3 })
      expect(await send(mcp, id, leave, closing)).toMatchObject({ status: 'left', sequence: 3 })
      expect((await live.next('people')).people).toHaveLength(1)
      expect(await send(http, id, observe(session))).toHaveProperty('refused', 'not_allowed')
      expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(4)
    } finally {
      live.leave()
    }
  } finally {
    await files.close()
  }
}, 120000)
it('E01 T12 isolates authorized spreadsheet selections by tenant, file, signed-in session and role [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, office } = files
    const foreign = await company(office, 'outside')
    const commenter = await joins(office, acme, 'reviewer', 'commenter')
    const id = await sheetWith(boss, 'Team', [[1, 2]], acme.shared)
    const other = await sheetWith(boss, 'Separate', [[3, 4]], acme.shared)
    const agent = await agentOf(mia)
    const session = await start(agent, id)
    for (const who of [boss, mia, await agentOf(mia), await agentOf(boss)])
      expect(await send(who, id, observe(session))).toHaveProperty('refused', 'not_allowed')
    expect(await send(agent, other, observe(session))).toHaveProperty('refused', 'not_allowed')
    expect(await send(foreign.boss, id, observe(session))).toHaveProperty('refused', 'not_found')
    expect(await send(commenter, id, join())).toHaveProperty('refused', 'not_allowed')
    expect(await send(await agentOf(mia, true), id, join())).toHaveProperty('refused', 'not_allowed')
    expect(await send(boss, id, join('Missing!B1'))).toHaveProperty('refused', 'invalid')
    expect(await send(boss, id, join('Sheet1!B1', 0))).toHaveProperty('refused', 'changed_since')
    expect(await send(agent, id, { ...join(), person: 'u_2' })).toHaveProperty('refused', 'invalid')
    const observer = await start(boss, id)
    const seen = await send(boss, id, observe(observer))
    expect(JSON.stringify(seen)).toContain('mia')
    expect(JSON.stringify(seen)).not.toContain(session)
    await boss.edit(id, [{ edit: 'deleteRows', rows: 'Sheet1!1:1' }])
    const after = await send(agent, id, observe(session))
    expect(after).toMatchObject({ revision: 2, sequence: 1, status: 'selecting' })
    expect(after).not.toHaveProperty('selection')
    expect(
      await send(agent, id, { action: 'select', session, selection: 'Sheet1!A2', baseRevision: 2, sequence: 1 }),
    ).toMatchObject({ selection: 'Sheet1!A2', sequence: 2 })
    good(await office.settings.removePerson(boss.key, good(await office.settings.me(mia.key)).person.id))
    expect(await send(agent, id, observe(session))).toHaveProperty('refused')
    const fresh = await send(boss, id, join('Sheet1!B1', 2))
    expect(fresh).toHaveProperty('status', 'selecting')
    expect(JSON.stringify(fresh)).not.toContain('mia')
  } finally {
    await files.close()
  }
}, 120000)
it('E01 T12 drops a closed live connection immediately and expires abandoned selections without adding history [cap:SH-63] [cap:ACTION-SESSION]', async () => {
  const files = await realOffice()
  try {
    const { office, clock } = files
    const acme = await company(office, 'inside')
    const { boss } = acme
    const mia = await joins(office, acme, 'mia', 'editor')
    const id = await sheetWith(boss, 'Live', [[1, 2]], acme.shared)
    const live = goesLive(office, mia, id, 1)
    try {
      await live.next('welcome')
      const session = await start(mia, id)
      live.leave()
      expect(await send(mia, id, observe(session))).toHaveProperty('refused', 'not_allowed')
    } finally {
      live.leave()
    }
    const agent = await agentOf(mia)
    const active = await start(agent, id)
    clock.passes(20000)
    expect(await send(agent, id, observe(active))).toMatchObject({ status: 'selecting' })
    clock.passes(11000)
    office.rooms.tick()
    expect(await send(agent, id, observe(active))).toHaveProperty('refused', 'not_allowed')
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(1)
  } finally {
    await files.close()
  }
}, 120000)
