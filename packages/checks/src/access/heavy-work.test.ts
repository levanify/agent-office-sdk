import { monitorEventLoopDelay } from 'node:perf_hooks'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { fileWorkers } from '@office/server'
import { agentOf, company, idIn, type Caller, type Company } from '../server/test-office.ts'
import { fontFolder, realOffice, type RealOffice } from './office-with-real-files.ts'

const rows = 6_000
const heavy: readonly (readonly [string, readonly (readonly unknown[])[]])[] = [
  ['calls itself very often', [['=LET(f,LAMBDA(f,n,IF(n<2,n,f(f,n-1)+f(f,n-2))),f(f,40))']]],
  ['goes round inside of going round', [['=SUM(MAP(SEQUENCE(1000),LAMBDA(x,SUM(MAP(SEQUENCE(1000),LAMBDA(y,SUM(SEQUENCE(1000))*x*y))))))']]],
  ['multiplies two large tables', [['=SUM(MMULT(SEQUENCE(1500,1500),SEQUENCE(1500,1500)))']]],
  ['looks up a long list in a long list', [['=SUM(XLOOKUP(SEQUENCE(100000),SEQUENCE(100000),SEQUENCE(100000)))']]],
  ['adds up for billions of months', [['=CUMIPMT(0.01,2147483647,100,1,2147483647,0)']]],
  ['searches with many stars', [['=SEARCH("*a*a*a*a*a*a*a*a*a*a*a*a*b",REPT("a",32000))']]],
  ['grows a text', [['=LEN(SUBSTITUTE(REPT("a",32000),"a",REPT("b",32000)))']]],
]
describe('formulas that take very long', () => {
  const told: unknown[] = []
  let its: RealOffice, acme: Company, bolt: Company, agent: Caller
  beforeAll(async () => {
    its = await realOffice({ workshop: fileWorkers(fontFolder, (error) => { told.push(error) }, { secondsToStart: 300 }) })
    acme = await company(its.office, 'acme'); bolt = await company(its.office, 'bolt'); agent = await agentOf(acme.boss)
  }, 600_000)
  afterAll(async () => { await its.close() })
  const longestStop = async (work: () => Promise<unknown>): Promise<number> => {
    const stops = monitorEventLoopDelay({ resolution: 5 })
    stops.enable()
    await work()
    stops.disable()
    return stops.max / 1_000_000
  }
  it.each(heavy)('V11 does not let a formula that %s stop the server for others', async (_name, values) => {
    const id = idIn(await agent.do('create', { type: 'spreadsheet', title: 'Heavy' })), other = idIn(await bolt.boss.do('create', { type: 'spreadsheet', title: 'Other' }))
    let answers = 0
    const stop = await longestStop(async () => {
      const edit = agent.tryEdit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }])
      for (let i = 0; i < 5; i++) if (!isRefusal(await bolt.boss.send('fetch', { id: other, what: 'content' }))) answers++
      const done = await edit
      if (isRefusal(done)) expect(done.refused).toMatch(/^(too_large|took_too_long)$/)
    })
    expect(answers).toBe(5)
    expect(stop).toBeLessThan(10_000)
    expect(isRefusal(await agent.send('fetch', { id, what: 'content' }))).toBe(false)
    expect([...its.noted, ...told]).toEqual([])
  }, 600_000)
  it('V11 still works out a long column of running totals, in a worker, and everything after it', async () => {
    const id = idIn(await agent.do('create', { type: 'spreadsheet', title: 'Long' }))
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: Array.from({ length: rows }, (_, row) => [1, `=SUM($A$1:A${row + 1})`]) }])
    expect(JSON.stringify(await agent.read(id, { place: `Sheet1!B${rows}` }))).toContain(`"value":${rows}`)
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[101]] }])
    expect(JSON.stringify(await agent.read(id, { place: `Sheet1!B${rows}` }))).toContain(`"value":${rows + 100}`)
    const back = await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[2]] }])
    await agent.do('undo', { of: [idIn(back, 'change')] })
    expect(JSON.stringify(await agent.read(id, { place: `Sheet1!B${rows}` }))).toContain(`"value":${rows + 100}`)
    expect([...its.noted, ...told]).toEqual([])
  }, 600_000)
})
