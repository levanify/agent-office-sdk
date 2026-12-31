import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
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
} from './test-office.ts'

const fonts = new URL('../../../draw/fonts/', import.meta.url)
const Cell = giving({
  value: Schema.optional(Schema.Unknown),
  error: Schema.optional(Schema.String),
  iteration: Schema.optional(giving({ status: Schema.optional(Schema.String) })),
})
const Field = giving({ minimum: Schema.optional(Schema.Finite), maximum: Schema.optional(Schema.Finite) })
const Command = giving({
  id: Schema.String,
  permission: Schema.String,
  schema: giving({ properties: Schema.Record(Schema.String, Field) }),
})
async function fee(who: Caller, id: string) {
  const [cell] = listIn(await who.read(id, { place: 'Sheet1!C1' }), 'cells', Schema.Array(Cell)).flat()
  if (cell === undefined) throw new Error('Missing fee')
  return cell
}
const amount = async (who: Caller, id: string): Promise<number> => Number((await fee(who, id)).value)
async function basis(who: Caller, id: string) {
  const look = await who.do('fetch', { id, what: 'outline' })
  return { id, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
}

it('N10 T16 finds the circle settings, changes them once with a colleague and keeps them through undo, redo and a restart [cap:SH-45]', async () => {
  const place = await makePlace(),
    types = await joinedTypes(fonts)
  let office = openOffice(place, { types })
  try {
    const { port } = await office.listen({ port: 0 }),
      origin = `http://127.0.0.1:${port}`,
      acme = await company(office, 'acme'),
      mia = await joins(office, acme, 'mia', 'editor')
    const http = overHttp(await agentOf(acme.boss), origin).caller,
      mcp = overMcp(await agentOf(mia), origin),
      reader = overHttp(await agentOf(mia, true), origin).caller
    const id = await sheetWith(acme.boss, 'Loan', [[100, '=A1+C1', '=B1*0.1']], acme.shared),
      before = await fee(http, id)
    expect(before.iteration).toBeUndefined()
    const detail = { id, what: 'capabilities', place: 'spreadsheet.setCalculation' }
    const [command] = listIn(await mcp.do('fetch', detail), 'operations', Command)
    expect(command?.permission).toBe('allowed')
    expect(command?.schema.properties['loops']).toBeDefined()
    expect(command?.schema.properties['loopCount']).toMatchObject({ minimum: 1, maximum: 32767 })
    expect(command?.schema.properties['loopChange']).toMatchObject({ minimum: 0, maximum: 1000 })
    expect(listIn(await reader.do('fetch', detail), 'operations', Command)[0]?.permission).toBe('denied')

    const turnOn = {
      ...(await basis(http, id)),
      changeId: http.changeId(),
      edits: [{ edit: 'setCalculation', loops: true, loopCount: 200, loopChange: 0.000001 }],
    }
    const on = await http.do('edit', turnOn),
      again = await http.do('edit', turnOn)
    expect(idIn(again, 'change')).toBe(idIn(on, 'change'))
    expect(numberIn(await mcp.read(id))).toBe(numberIn(on))
    expect(await amount(mcp, id)).toBeCloseTo(100 / 9, 4)

    const both = [await basis(http, id), await basis(mcp, id)] as const
    expect(both[0].baseRevision).toBe(both[1].baseRevision)
    const [limit, input] = await Promise.all([
      http.send('edit', {
        ...both[0],
        changeId: http.changeId(),
        edits: [{ edit: 'setCalculation', loopCount: 150 }],
      }),
      mcp.send('edit', {
        ...both[1],
        changeId: mcp.changeId(),
        edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[900]] }],
      }),
    ])
    expect([good(limit)['status'], good(input)['status']]).toEqual(['done', 'done'])
    expect(await amount(http, id)).toBeCloseTo(100, 4)

    const back = await mcp.do('undo', { of: [idIn(good(input), 'change')] })
    expect(await amount(http, id)).toBeCloseTo(100 / 9, 4)
    await mcp.do('undo', { of: [idIn(back, 'change')] })
    expect(await amount(http, id)).toBeCloseTo(100, 4)
    const off = await http.do('undo', { of: [idIn(good(limit), 'change'), idIn(on, 'change')] })
    expect(await fee(mcp, id)).toEqual(await fee(http, id))
    expect((await fee(http, id)).iteration).toBeUndefined()
    await http.do('undo', { of: [idIn(off, 'change')] })
    expect(await amount(mcp, id)).toBeCloseTo(100, 4)
    const kept = await fee(http, id)
    expect(kept.iteration).toBeDefined()

    await office.close()
    office = openOffice(place, { types, origin })
    await office.listen({ port })
    const later = overHttp(await agentOf(acme.boss.on(office)), origin).caller
    expect(await fee(later, id)).toEqual(kept)
    await later.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[90]] }])
    expect(await amount(later, id)).toBeCloseTo(10, 4)
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
