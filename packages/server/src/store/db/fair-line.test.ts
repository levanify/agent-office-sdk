import { Effect } from 'effect'
import { expect, it } from 'vitest'
import { FairLine, sharesOf } from './fair-line.ts'

async function orderOf(asking: readonly (readonly string[])[], perOrganisation: number): Promise<readonly string[]> {
  const line = new FairLine(sharesOf(2, [perOrganisation, 1 / 2])),
    went: string[] = [],
    running: (() => void)[] = []
  const all = asking.map(async (path) => {
    const done = await Effect.runPromise(line.turn(path))
    went.push(path.join(' '))
    running.push(() => {
      Effect.runSync(done)
    })
  })
  while (went.length < asking.length || running.length > 0) {
    await Promise.resolve()
    running.shift()?.()
  }
  await Promise.all(all)
  return went
}
const times = (path: readonly string[], count: number): readonly (readonly string[])[] =>
  Array.from({ length: count }, () => path)

it('V11 lets a colleague go before the many waiting files of two others [cap:WORK-H1]', async () => {
  const many = [...times(['acme', 'ann'], 10), ...times(['acme', 'ben'], 10)]
  expect((await orderOf([...many, ['acme', 'cleo']], 1)).indexOf('acme cleo')).toBeLessThan(4)
})
it('V11 goes round between organisations and between people [cap:WORK-H1]', async () => {
  const went = await orderOf(
    [...times(['acme', 'ann'], 6), ...times(['bolt', 'bob'], 6), ...times(['core', 'cy'], 6)],
    1 / 2,
  )
  expect(went.slice(3, 12).toSorted()).toEqual(
    [...times(['acme', 'ann'], 3), ...times(['bolt', 'bob'], 3), ...times(['core', 'cy'], 3)].map((path) =>
      path.join(' '),
    ),
  )
})
