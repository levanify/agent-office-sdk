import { expect, it } from 'vitest'
import { actionClient, refuse } from '../public.ts'

it('T13 refuses circular or over-deep data before dispatch and accepts shared values [cap:WORK-K1]', async () => {
  const sent: unknown[] = []
  const client = actionClient(async (_name, data) => {
    sent.push(data)
    return refuse('not_allowed', 'Read only')
  })
  const send = (data: unknown) =>
    client.prepare('edit', {
      id: 'a',
      changeId: 'g1-b',
      request: 'q',
      seen: ['s'],
      baseRevision: 1,
      edits: [{ edit: 'setCells', data }],
    })
  const cycle: unknown[] = []
  cycle.push(cycle)
  const row = [0, null]
  let nested: unknown = row
  for (let i = 0; i < 64; i++) nested = [nested]
  expect(send(nested)).toMatchObject({ refused: 'invalid' })
  expect(send(cycle)).toMatchObject({ refused: 'invalid' })
  expect(sent).toEqual([])
  const good = send([row, row])
  if ('refused' in good) throw Error(good.message)
  await good.send()
  expect(sent).toMatchObject([
    {
      edits: [
        {
          data: [
            [0, null],
            [0, null],
          ],
        },
      ],
    },
  ])
})
