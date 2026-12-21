import { expect } from 'vitest'
import type { Reply } from '@office/server'
import type { Refusal } from '@office/core'
import { textEntry } from './linked-values.ts'
import { agentOf, good, type Company, idIn, listIn, numberIn, type Caller } from './test-office.ts'
export const texts = async (
  who: Caller,
  id: string,
  more: Readonly<Record<string, unknown>> = {},
): Promise<readonly string[]> => listIn(await who.read(id, more), 'text', textEntry).map((t) => t.text)
export const bytesAt = async (reply: Reply): Promise<Uint8Array> => {
  const answer = await fetch(idIn(reply, 'url'))
  expect(answer.status).toBe(200)
  return new Uint8Array(await answer.arrayBuffer())
}
export const send = (who: Caller, id: string, look: Reply, edits: readonly object[]): Promise<Reply | Refusal> =>
  who.send('edit', {
    id,
    changeId: who.changeId(),
    request: idIn(look, 'request'),
    seen: [idIn(look, 'seen')],
    reliedOn: [idIn(look, 'seen')],
    baseRevision: numberIn(look),
    edits,
  })

export async function refreshChart(acme: Company, id: string, kind: 'document' | 'deck'): Promise<Caller> {
  const source = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Drivers', in: acme.shared }))
  await acme.boss.edit(source, [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['', 'Cloud'],
        ['2024', 310],
        ['2025', 320],
      ],
    },
  ])
  const agent = await agentOf(acme.boss),
    from = { artifact: source, address: 'Sheet1!B3' }
  good(
    await send(agent, id, await agent.read(id), [
      {
        edit: 'addChart',
        ...(kind === 'deck' ? { on: 'Slide 2' } : { where: 'end' }),
        kind: 'column',
        name: 'Growth',
        data: { artifact: source, range: 'Sheet1!A1:B3' },
      },
      { edit: 'linkTo', at: kind === 'deck' ? 'Slide 1/Title 1' : 'paragraph 2', part: { find: '12%' }, ...from },
    ]),
  )
  await agent.edit(source, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[777]] }])
  const trace = async (): Promise<string> => JSON.stringify((await agent.do('fetch', { id, what: 'trace' }))['sources'])
  await expect.poll(trace, { timeout: 10_000 }).toContain('"changed"')
  await agent.edit(id, [{ edit: 'updateLinks', links: 'all' }])
  expect(await trace()).not.toContain('"changed"')
  expect(await trace()).toMatch(/Sheet1!A1:B3 in/)
  return agent
}
