import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { askMcp, overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const heading = Schema.Struct({
  id: Schema.String.check(Schema.isMinLength(1)),
  place: Schema.String,
  depth: Schema.Int,
  parent: Schema.optional(Schema.String),
})
const tree = Schema.TupleWithRest(Schema.Tuple([heading, heading, heading, heading]), [
  Schema.Struct({ depth: Schema.optional(Schema.Never) }),
])
const tools = Schema.Struct({
  result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String, inputSchema: Schema.Unknown })) }),
})
const fetchInput = Schema.Struct({
  properties: Schema.Struct({ what: Schema.Struct({ enum: Schema.Array(Schema.String) }) }),
})
const jumps = (page: Page) => page.locator('.ao-outline .ao-jump')
const selected = (page: Page) =>
  jumps(page).evaluateAll((items) => items.findIndex((item) => item.getAttribute('aria-current') === 'true'))

async function choose(page: Page, index: number) {
  await page.getByRole('button', { name: 'Outline', exact: true }).click()
  await until(() => jumps(page).locator('b').allTextContents(), ['Sales', 'Profit', 'Sales', 'Profit'])
  await jumps(page).nth(index).click()
  await until(() => selected(page), index)
}

async function outline(client: Caller, id: string) {
  const reply = await client.read(id, { what: 'outline' })
  const [first, left, second, right] = Schema.decodeUnknownSync(tree)(reply['outline'])
  expect([first.depth, left.depth, second.depth, right.depth]).toEqual([1, 3, 1, 3])
  expect([left.parent, right.parent]).toEqual([first.id, second.id])
  const entries = [first, left, second, right]
  expect(new Set(entries.map((entry) => entry.id)).size).toBe(4)
  for (const entry of entries) expect(entry.place).toBe(entry.id)
  return { revision: numberIn(reply), first, left, second, right }
}

it('W02 keeps each editor on the same duplicate heading when an agent moves its section [cap:DO-16]', async () => {
  const site = await Site.open()
  try {
    const group = await site.found(),
      peer = await joins(site.office, group, 'reader', 'editor')
    const id = idIn(
      await group.boss.do('create', { type: 'document', title: 'Quarterly performance', in: group.shared }),
    )
    const sales = { paragraph: 'Sales', named: 'Heading 1' },
      profit = { paragraph: 'Profit', named: 'Heading 3' }
    const start = numberIn(
      await group.boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [sales, profit, sales, profit] }]),
    )
    const agent = await agentOf(group.boss),
      http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const listed = Schema.decodeUnknownSync(tools)((await askMcp(site.address, agent.key, 'tools/list')).json)
    const fetchTool = listed.result.tools.find((t) => t.name === 'fetch')
    expect(Schema.decodeUnknownSync(fetchInput)(fetchTool?.inputSchema).properties.what.enum).toContain('outline')
    const before = await outline(http, id)
    expect(before.revision).toBe(start)
    expect(await outline(mcp, id)).toEqual(before)
    const size = { width: 1600, height: 900 }
    const one = await site.as(group.boss, '/files/' + id, size),
      two = await site.as(peer, '/files/' + id, size)
    await choose(one.page, 1)
    await choose(two.page, 3)
    expect(await selected(one.page)).toBe(1)
    expect(await outline(http, id)).toEqual(before)
    const page = { id, what: 'outline', limit: 1 }
    const after = idIn(await http.do('fetch', page), 'next')
    const moved = await mcp.edit(id, [{ edit: 'moveBlocks', blocks: [before.first.id, before.left.id], where: 'end' }])
    expect(numberIn(moved)).toBe(start + 1)
    await until(() => selected(one.page), 3)
    await until(() => selected(two.page), 1)
    expect(await http.send('fetch', { ...page, after })).toHaveProperty('refused', 'changed_since')
    const expected = {
      revision: start + 1,
      first: before.second,
      left: before.right,
      second: before.first,
      right: before.left,
    }
    const outsider = overMcp(await agentOf((await company(site.office, 'outside')).boss), site.address)
    for (const target of [before.left, before.right]) {
      const ask = { id, what: 'object', place: target.id }
      expect(await mcp.do('fetch', ask)).toMatchObject({ objects: [{ id: target.id }] })
      expect(await outsider.send('fetch', ask)).toHaveProperty('refused', 'not_found')
    }
    await one.page.reload()
    await choose(one.page, 3)
    expect(await selected(two.page)).toBe(1)
    for (const client of [http, mcp]) expect(await outline(client, id)).toEqual(expected)
  } finally {
    await site.close()
  }
}, 180_000)
