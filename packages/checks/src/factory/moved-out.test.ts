import { expect, it } from 'vitest'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { scopeAt } from '../../factory/expanded/catalog.ts'
import { beforeMove, isCaseGone, isGone, isOut, movedOutAt, readMovedOut } from '../../factory/expanded/moved-out.ts'
import { ourRepository } from './small-repository.ts'

const hash = (letter: string): string => letter.repeat(64)
const moved = readMovedOut(
  JSON.stringify({
    decided: '2026-12-24',
    why: 'A project of its own',
    products: [{ to: 'another-sdk', starts: ['BO-', 'CMD-BOARD-'] }],
    gone: ['packages/board/', 'packages/server/src/board.ts'],
    cases: [{ file: 'packages/a/src/a.test.ts', title: 'A01 adds a frame' }],
    failures: [],
    shared: [{ path: 'packages/a/src/a.ts', before: hash('a'), now: hash('b') }],
  }),
)

it('M04 takes only the listed features, files and cases of a moved product off the registry [cap:WORK-G1]', () => {
  expect(['BO-01', 'CMD-BOARD-ADD-FRAME', 'SH-01', 'CMD-DECK-ADD-SLIDE'].map((id) => isOut(moved, id))).toEqual([
    true,
    true,
    false,
    false,
  ])
  expect(
    ['packages/board/src/a.ts', 'packages/server/src/board.ts', 'packages/server/src/board.ts.old'].map((path) =>
      isGone(moved, path),
    ),
  ).toEqual([true, true, false])
  expect(isCaseGone(moved, 'packages/a/src/a.test.ts', 'A01 adds a frame')).toBe(true)
  expect(isCaseGone(moved, 'packages/a/src/a.test.ts', 'A01 adds a sheet')).toBe(false)
})

it('M04 keeps a measurement from before the move only while the file is as the move left it [cap:WORK-G1]', () => {
  const before = beforeMove(moved)
  expect(before('packages/a/src/a.ts', hash('b'))).toBe(hash('a'))
  expect(before('packages/a/src/a.ts', hash('c'))).toBe(hash('c'))
  expect(before('packages/a/src/other.ts', hash('b'))).toBe(hash('b'))
})

it('M04 lets a contract return to an earlier shape only with a reason [cap:WORK-G1]', async () => {
  const source = (await scopeAt(ourRepository)).find(({ id }) => id === 'ACTION-CREATE')
  if (source === undefined) throw Error('No create contract')
  const first = { id: source.id, field: 'inputs', prior: source.inputs.slice(-64), current: hash('a') },
    back = { ...first, prior: first.current, current: first.prior }
  expect(() => evolve([source], [first, back])).toThrow()
  expect(evolve([source], [first, { ...back, returns: 'The product left' }])[0]?.inputs).toBe(source.inputs)
})

it('M04 names the project that each moved feature went to [cap:WORK-G1]', async () => {
  const { products } = await movedOutAt(ourRepository),
    ids = (await scopeAt(ourRepository)).map(({ id }) => id)
  expect(products.map(({ to }) => to)).toEqual(['agent-whiteboard-sdk', 'agent-tables-sdk'])
  expect(ids.filter((id) => /^(BO|RT|CMD-BOARD|CMD-RECORDS|WORK-[AB])-?\d?/.test(id))).toEqual([])
})
