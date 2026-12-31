import { execFile } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { fewest, kindOf, makeShorter, playChain } from './frame.ts'
import { isKnown, knownFaults } from './known-faults.ts'
import { breaksAtThree } from './made-to-fail.ts'

describe('a long run that fails', () => {
  it('M01 keeps only the steps that it takes to fail, each with the numbers that it had in the long chain', async () => {
    const opened = await breaksAtThree.opens(),
      chain = { seed: 5, length: breaksAtThree.length },
      whole = await playChain(breaksAtThree, opened, chain),
      short = await makeShorter(breaksAtThree, opened, chain)
    expect(whole.steps.length).toBeGreaterThan(3)
    expect(short?.steps).toHaveLength(3)
    expect(short?.wrong).toBe(whole.wrong)
    expect((await playChain(breaksAtThree, opened, chain, short?.steps)).wrong).toBe(whole.wrong)
  })
  it('M01 does the same twice from one seed, and something else from another', async () => {
    const opened = await breaksAtThree.opens(),
      play = (seed: number) => playChain(breaksAtThree, opened, { seed, length: 40 }),
      [first, again, other] = [await play(7), await play(7), await play(8)]
    expect(again).toEqual(first)
    expect(other).not.toEqual(first)
  })
  it('M01 does not follow another fault while it makes a chain shorter, and finds faults that need two steps far apart', async () => {
    expect(kindOf('Sheet1!B12 shows 3, and not 4\nmore')).toBe(kindOf('Sheet1!B7 shows 12, and not 99'))
    expect(kindOf('The file has faults: "a"')).not.toBe(kindOf('The undo was refused'))
    expect(
      await fewest(
        Array.from({ length: 50 }, (_, i) => i),
        (kept) => Promise.resolve(kept.includes(3) && kept.includes(44)),
      ),
    ).toEqual([3, 44])
  })
  const command = (...asked: readonly string[]): Promise<{ readonly code: unknown; readonly said: string }> =>
    new Promise((done) => {
      execFile(
        process.execPath,
        [fileURLToPath(new URL('../../run/long.mjs', import.meta.url)), ...asked],
        (error, said) => {
          done({ code: error?.code ?? 0, said })
        },
      )
    })
  it('M01 plays the shorter chain again with the command that it names', async () => {
    const whole = await command('planted-fault', '--seed', '5', '--chains', '1'),
      [, again = ''] = /long\.mjs (planted-fault .*)/.exec(whole.said) ?? [],
      short = await command(...again.split(' '))
    expect([whole.code, short.code]).toEqual([1, 1])
    expect(whole.said).toContain('planted-fault, seed 5: Three large numbers')
    expect(again.split(',')).toHaveLength(3)
    expect(short.said).toContain('1 chains with 3 steps from seed 5 to 5, 1 wrong')
  }, 240_000)
  it('M01 says so when a fault does not come again, and still counts each chain and each step once', async () => {
    const { code, said } = await command('planted-once', '--seed', '1', '--chains', '4')
    expect(code).toBe(1)
    expect(said).toContain('planted-once, seed 2: It was wrong this one time')
    expect(said).toContain('It did not come again when it was played once more')
    expect(said).toContain('4 chains with 8 steps from seed 1 to 4, 1 wrong')
  }, 240_000)
  it('M01 knows a fault of the list only in its own chain, and only while it says the same', async () => {
    for (const { run, seed, length, begins } of knownFaults) {
      expect(isKnown(run, seed, length, begins + ' and more')).toBe(true)
      expect([
        isKnown(run, seed + 1, length, begins),
        isKnown(run, seed, length + 1, begins),
        isKnown('chart-deck', seed, length, begins),
        isKnown(run, seed, length, 'The undo was refused'),
      ]).toEqual([false, false, false, false])
    }
    const known = await command('chart-uploaded-sheet', '--seed', '3630133', '--chains', '1'),
      alone = await command('chart-uploaded-sheet', '--seed', '3630133', '--length', '8', '--only', '3,4')
    expect([known.code, alone.code]).toEqual([0, 1])
    expect(known.said).toContain('0 wrong, 1 known')
  }, 240_000)
  it('M01 names the seed of a chain that throws or never ends, and goes on with the next one', async () => {
    for (const [name, why] of [
      ['planted-throw', 'It was thrown on purpose'],
      ['planted-hang', 'nothing came for 3 seconds'],
    ] as const) {
      const { code, said } = await command(name, '--seed', '1', '--chains', '4')
      expect(code).toBe(1)
      expect(said).toMatch(new RegExp(`${name}, seed 2: .*${why}`))
      expect(said).toMatch(/seed 1 to 4, 1 wrong/)
    }
  }, 240_000)
  it('M01 refuses a run that does not exist and numbers that are none, instead of passing', async () => {
    const [unknown, odd, passes] = [
      await command('planted-nothing'),
      await command('planted-throw', '--steps', 'many'),
      await command('planted-throw', '--seed', '3', '--steps', '4'),
    ]
    expect([unknown.code, odd.code, passes.code]).toEqual([1, 1, 0])
    expect(unknown.said).toContain('There is no run called planted-nothing')
    expect(passes.said).toContain('2 chains with 4 steps from seed 3 to 4, 0 wrong')
  }, 240_000)
})
