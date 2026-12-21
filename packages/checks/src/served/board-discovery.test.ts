import { boardFrames, Contract, describeAll, registryOf } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { notes } from '../server/notes-served.ts'

const type = z.object({ 'x-known': z.array(z.string()), description: z.string() })
const object = z.object({ properties: z.object({ frame: z.object({ description: z.string() }).optional() }) })
const actions = z.object({
  create: z.object({ reply: z.object({ properties: z.object({ type }) }) }),
  fetch: z.object({ reply: z.object({ properties: z.object({ type, objects: z.object({ items: object }) }) }) }),
  search: z.object({
    reply: z.object({
      properties: z.object({ results: z.object({ items: z.object({ properties: z.object({ type }) }) }) }),
    }),
  }),
})
const catalog = z.object({ actions })

it('T13 limits reply kinds and frame geometry to the installed Board host [cap:WORK-K2]', () => {
  const contract = new Contract()
  for (const installed of [[notes], [boardFrames()], [notes, boardFrames()], []]) {
    const hasBoard = installed.some((item) => item.name === 'board')
    const expected = [...installed.map((item) => item.name), 'folder', 'workspace']
    const { create, fetch, search } = catalog.parse(describeAll(contract, 'test', registryOf(installed), [])).actions
    for (const value of [
      create.reply.properties.type,
      fetch.reply.properties.type,
      search.reply.properties.results.items.properties.type,
    ]) {
      expect(value['x-known']).toEqual(expected)
      expect(value.description.includes('board')).toBe(hasBoard)
    }
    expect(fetch.reply.properties.objects.items.properties.frame !== undefined).toBe(hasBoard)
  }
})
