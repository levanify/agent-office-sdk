import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, numberIn } from './test-office.ts'
it('H03 L04 L07 guards a two-source Word chart refresh against stale or incomplete review before either value changes [cap:CMD-DOCUMENT-UPDATE-LINKS] [cap:DO-41]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, origin } = files,
      writer = await agentOf(boss)
    const http = overHttp(writer, origin).caller,
      mcp = overMcp(writer, origin)
    const range = 'Sheet1!A1:B2'
    const source = (title: string, n: number) =>
      sheetWith(
        boss,
        title,
        [
          ['Year', 'Total'],
          ['FY24', n],
        ],
        acme.shared,
      )
    const north = await source('North', 27),
      south = await source('South', 42)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Traffic', in: acme.shared }))
    const add = (artifact: string, title: string) => ({
      edit: 'addChart',
      kind: 'column',
      where: 'end',
      title,
      data: { artifact, range },
    })
    await mcp.edit(id, [add(north, 'North'), add(south, 'South')])
    const links = ['chart 1', 'chart 2']
    const values = async () =>
      Promise.all(
        links.map(async (place) => {
          const reply = await http.read(id, { what: 'object', place })
          return JSON.stringify(reply['objects'])
        }),
      )
    const before = await values()
    expect(before[0]).toContain('FY24 | 27')
    expect(before[1]).toContain('FY24 | 42')
    const review = async (artifact: string) => ({
      artifact,
      revision: numberIn(await http.read(artifact, { place: range })),
    })
    const change = (artifact: string, n: number) =>
      boss.edit(artifact, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[n]] }])
    const old = await review(north)
    await change(north, 85)
    await change(south, 96)
    const first = await review(north),
      second = await review(south)
    const update = (sourceRevisions: readonly (typeof first)[], selection: readonly string[] | 'all' = links) => ({
      edit: 'updateLinks',
      links: selection,
      sourceRevisions,
    })
    for (const refresh of [
      update([old, second]),
      update([second]),
      update([first, first, second]),
      update([first, second], [links[0] ?? '']),
      update([first, second], 'all'),
    ]) {
      expect(await mcp.tryEdit(id, [refresh])).toHaveProperty('refused', 'invalid')
      expect(await values()).toEqual(before)
    }
    const updated = await http.tryEdit(id, [update([first, second])])
    expect(isRefusal(updated)).toBe(false)
    const after = await values()
    expect(after[0]).toContain('FY24 | 85')
    expect(after[1]).toContain('FY24 | 96')
    await mcp.do('undo', { of: [idIn(good(updated), 'change')] })
    expect(await values()).toEqual(before)
  } finally {
    await files.close()
  }
}, 120000)
