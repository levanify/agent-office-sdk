import { contactTables, fileWorkers } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { given, sent } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice } from './test-office.ts'

async function formats(origin: string, key: string, installed: boolean) {
  const choices = z.object({ properties: z.object({ format: z.object({ enum: z.array(z.string()) }) }) })
  const catalog = z.object({ actions: z.object({ download: z.object({ input: choices }) }) })
  const listing = z.object({
    result: z.object({ tools: z.array(z.object({ name: z.string(), inputSchema: z.unknown() })) }),
  })
  const { actions } = catalog.parse((await new Browser(origin).get('/v1/description')).json)
  const { tools } = listing.parse((await askMcp(origin, key, 'tools/list')).json).result
  expect(choices.parse(tools.find((tool) => tool.name === 'download')?.inputSchema)).toEqual(actions.download.input)
  expect(actions.download.input.properties.format.enum.includes('records')).toBe(installed)
}

it('T16 A02 keeps the uploaded contact bytes separate from current worker exports [cap:RT-01] [cap:WORK-K2]', async () => {
  const place = await makePlace()
  let office = openOffice(place)
  try {
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const own = await company(office, 'acme')
    const agent = await agentOf(own.boss),
      reader = await agentOf(await joins(office, own, 'viewer', 'viewer'))
    await formats(origin, agent.key, false)
    await office.close()
    const fonts = new URL('../../../draw/fonts/', import.meta.url)
    const failures: unknown[] = []
    office = openOffice(place, {
      types: [contactTables()],
      origin,
      workshop: fileWorkers(fonts, (error) => failures.push(error), { workers: 1, contactTables: true }),
    })
    await office.listen({ port })
    await formats(origin, agent.key, true)
    const http = overHttp(agent.on(office), origin).caller,
      mcp = overMcp(agent.on(office), origin)
    const ask = { type: 'records', title: 'New', in: own.shared }
    const plain = idIn(await mcp.do('create', ask))
    expect(await http.send('download', { id: plain, format: 'original' })).toMatchObject({ refused: 'not_found' })
    const archive = {
      version: 1,
      title: 'Old',
      tables: [
        {
          definition: {
            id: 't_1',
            label: 'Friends',
            fields: [{ id: 'f_1', kind: 'text', label: 'Name', required: true }],
          },
          rows: [{ id: 'r_2', values: [{ field: 'f_1', display: 'Café' }] }],
        },
      ],
    }
    const bytes = new TextEncoder().encode(JSON.stringify(archive, null, 2) + '\n')
    const from = await sent(http, 'contacts.records', bytes)
    const id = idIn(await mcp.do('create', { ...ask, from }))
    const current = await given(mcp, id, { format: 'records' })
    expect(z.json().parse(JSON.parse(new TextDecoder().decode(current)))).toEqual({ ...archive, title: 'New' })
    const original = { id, format: 'original' }
    expect(await overMcp(reader.on(office), origin).send('download', original)).toMatchObject({
      refused: 'not_allowed',
    })
    const link = await http.send('download', original)
    expect(link).toMatchObject({ status: 'ready', copy: 'full', revision: 0 })
    const answer = await fetch(idIn(good(link), 'url'))
    expect(answer.status).toBe(200)
    expect(answer.headers.get('content-disposition')).toContain('contacts.records')
    expect(new Uint8Array(await answer.arrayBuffer())).toEqual(bytes)
    expect(failures).toEqual([])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
