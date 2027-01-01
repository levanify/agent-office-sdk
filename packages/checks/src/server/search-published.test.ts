import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, listIn, makePlace, openOffice, type Caller } from './test-office.ts'

const hits = async (who: Caller, query: string) =>
  listIn(await who.do('search', { query }), 'results', Schema.Struct({ id: Schema.String })).map((hit) => hit.id)

it('T08 keeps draft text, removed words and deleted files out of agent searches [cap:ACTION-SEARCH]', async () => {
  const place = await makePlace()
  const office = openOffice(place)
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const team = await company(office, 'north')
    const { boss, shared } = team
    const stranger = await agentOf((await company(office, 'south')).boss)
    const agent = await agentOf(await joins(office, team, 'reader', 'editor'))
    const readers = [agent, overHttp(agent, origin).caller, overMcp(agent, origin)]
    const id = await boss.note('Almanac', ['Pomegranate'], shared)
    const change = (text: string) => ({ edit: 'setLine', at: 'L1', to: { text } })
    const draft = idIn(await agent.edit(id, [change('Apricot')], { draft: 'new' }), 'draft')
    expect(await agent.lines(id, { draft })).toEqual(['Apricot'])
    for (const who of readers) {
      expect(await hits(who, 'Pomegranate')).toContain(id)
      expect(await hits(who, 'Apricot')).toEqual([])
    }
    expect(await hits(stranger, 'Pomegranate')).toEqual([])
    await boss.edit(id, [change('Pineapple')])
    for (const who of readers) {
      expect(await hits(who, 'Pomegranate')).toEqual([])
      expect(await hits(who, 'Pineapple')).toContain(id)
      expect(await hits(who, 'Almanac')).toContain(id)
    }
    good(await boss.approve(await boss.do('delete', { id })))
    for (const who of readers) {
      for (const term of ['Apricot', 'Pineapple', 'Almanac']) expect(await hits(who, term)).toEqual([])
    }
  } finally {
    await office.close()
    await place.drop()
  }
}, 60000)
