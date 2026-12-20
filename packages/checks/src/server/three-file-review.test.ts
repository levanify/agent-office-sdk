import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith, type Files } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, type Caller } from './test-office.ts'

describe('reviewing three linked changes', () => {
  let files: Files
  beforeAll(async () => { files = await openFiles() }, 60_000)
  afterAll(async () => { await files.close() }, 60_000)
  const set = (value: number) => [{ edit: 'setCells', at: 'Sheet1!A1', values: [[value]] }]
  const prepare = async (who: Caller) => {
    const make = (name: string) => sheetWith(files.boss, name, [[1]], files.acme.shared)
    const id = await make('Summary'), costs = await make('Costs'), sales = await make('Sales')
    const draft = idIn(await who.edit(id, set(2), { draft: 'new' }), 'draft')
    await who.edit(costs, set(3), { draft, baseRevision: 0 })
    await who.edit(sales, set(4), { draft, baseRevision: 0 })
    const view = { id, what: 'draft', draft }
    const values = () => Promise.all([id, costs, sales].map((file) => cellsIn(files.boss, file, 'Sheet1!A1')))
    const merge = (review: string) => ({ id, draft, review, baseRevision: 1, changeId: who.changeId() })
    return { view, merge, costs, sales, values }
  }

  it('E14 T21 returns the same change on retry and undoes all three files together [cap:WORK-R4]', async () => {
    const { boss } = files, { view, merge, values } = await prepare(boss)
    const input = merge(idIn(await boss.do('fetch', view), 'review'))
    const first = await boss.do('merge', input)
    expect(first).toMatchObject({ status: 'merged' })
    const change = idIn(first, 'change')
    expect(await boss.send('merge', input)).toMatchObject({ status: 'merged', change })
    expect(await values()).toEqual([[[2]], [[3]], [[4]]])
    await boss.do('undo', { of: [change] })
    expect(await values()).toEqual([[[1]], [[1]], [[1]]])
  })

  it('E14 T21 invalidates the review after access to one of three files is removed [cap:WORK-R4]', async () => {
    const { boss, mia } = files, { view, merge, sales, values } = await prepare(mia)
    const input = merge(idIn(await mia.do('fetch', view), 'review'))
    good(await boss.approve(await boss.send('share', { id: sales, change: { kind: 'restrict', on: true }, changeId: boss.changeId() })))
    expect(await mia.send('merge', input)).toMatchObject({ refused: 'changed_since' })
    const current = await mia.do('fetch', view)
    expect(JSON.stringify(current)).not.toContain(sales)
    expect(current['review']).not.toBe(input.review)
    expect(await values()).toEqual([[[1]], [[1]], [[1]]])
  })

  it('E14 shows both other files when only one conflicts over HTTP and MCP [cap:WORK-R4]', async () => {
    const { origin, boss, mia } = files, agent = await agentOf(boss)
    const http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const { costs, sales, merge, view, values } = await prepare(http)
    const prior = merge(idIn(await http.do('fetch', view), 'review'))
    await mia.edit(costs, set(8))
    expect(await mcp.send('merge', prior)).toMatchObject({ refused: 'changed_since' })
    const current = idIn(await http.do('fetch', view), 'review')
    expect(current).not.toBe(prior.review)
    expect(await boss.send('merge', merge(current))).toMatchObject({ status: 'needs_review' })
    const page = await mcp.do('fetch', view)
    expect(page['alsoIn']).toHaveLength(2)
    expect(page['alsoIn']).toEqual(expect.arrayContaining([
      expect.objectContaining({ id: sales, open: 0, revision: 1, fileRevision: 1 }),
      expect.objectContaining({ id: costs, open: 1, revision: 1, fileRevision: 2 }),
    ]))
    expect(await http.do('fetch', view)).toMatchObject({ review: idIn(page, 'review'), alsoIn: page['alsoIn'] })
    expect(await values()).toEqual([[[1]], [[8]], [[1]]])
  })
})
