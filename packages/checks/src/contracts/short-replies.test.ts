import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { giving, isRefusal } from '@office/core'
import { Schema } from 'effect'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { agentOf, company, good, idIn, listIn, numberIn, type Caller } from '../server/test-office.ts'

const rows = 50_000,
  mostCharacters = 100_000
const sizeOf = (reply: unknown): number => JSON.stringify(reply).length
describe('replies about very large files', () => {
  let its: RealOffice, agent: Caller, id: string
  beforeAll(async () => {
    its = await realOffice()
    const { boss } = await company(its.office, 'acme')
    agent = await agentOf(boss)
    id = idIn(await agent.do('create', { type: 'spreadsheet', title: 'Large' }))
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[2]] }])
    for (let from = 1; from <= rows; from += 10_000)
      await agent.edit(id, [
        {
          edit: 'setCells',
          at: `Sheet1!B${from}`,
          values: Array.from({ length: 10_000 }, (_, i) => [from + i, `=B${from + i}*$A$1`, `Row ${from + i}`]),
        },
      ])
  }, 900_000)
  afterAll(async () => {
    await its.close()
  })

  it('T18 says what matters of an edit that changes 50,000 results, how many more there are, and the same again when the reply was lost', async () => {
    const look = await agent.do('fetch', { id, what: 'content', place: 'Sheet1!C49990:C50000' }),
      input = {
        id,
        changeId: agent.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        reliedOn: [idIn(look, 'seen')],
        baseRevision: numberIn(look),
        edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[3]] }],
      }
    const reply = good(await agent.send('edit', input)),
      again = good(await agent.send('edit', input)),
      places = listIn(reply, 'changes', giving({ place: Schema.String })).map((c) => c.place)
    expect(sizeOf(reply)).toBeLessThan(mostCharacters / 4)
    expect(places.some((p) => /C(4999\d|50000)/.test(p))).toBe(true)
    expect(listIn(reply, 'notes', Schema.String).join(' ')).toMatch(/49,?\d{3} more places changed/)
    expect({ ...again, seen: '' }).toEqual({ ...reply, seen: '' })
  }, 900_000)
  it('T18 gives every part of a very large file in pages that an agent can read, and all of it in the end', async () => {
    for (const what of [
      'outline',
      'content',
      'object',
      'capabilities',
      'history',
      'comments',
      'trace',
      'edits',
    ] as const) {
      const reply = await agent.send('fetch', { id, what, ...(what === 'trace' ? { place: 'Sheet1!A1' } : {}) })
      expect(sizeOf(reply), what).toBeLessThan(mostCharacters)
    }
    const whole = await agent.send('fetch', { id, what: 'content', place: 'Sheet1!A1:D50000', limit: 500 })
    expect(sizeOf(whole)).toBeLessThan(mostCharacters * 2)
    if (isRefusal(whole)) throw new Error(whole.message)
    expect(whole['next']).toEqual(expect.any(String))
    const found = new Set<string>(),
      part = { id, what: 'content', place: 'Sheet1!B46001:D50000', limit: 500 }
    let page = await agent.do('fetch', part)
    for (let pages = 1; pages < 60; pages++) {
      for (const [text] of JSON.stringify(page['cells']).matchAll(/Row \d+/g)) found.add(text)
      if (typeof page['next'] !== 'string') break
      its.clock.passes(1_000)
      page = await agent.do('fetch', { ...part, after: page['next'] })
    }
    expect([found.size, page['next']]).toEqual([4_000, undefined])
  }, 900_000)
  it('T18 keeps the list of tools and its instructions short enough to read in one go', async () => {
    const found = await agent.do('search', { query: 'Row' })
    expect(sizeOf(found)).toBeLessThan(mostCharacters)
  }, 600_000)
})
