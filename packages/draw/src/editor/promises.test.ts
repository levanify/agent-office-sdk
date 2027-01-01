import { afterEach, expect, it, vi } from 'vitest'
import { Lifetime } from './hooks/lifetime.ts'
import { narration, pictureOfCells, readClipboard, rested, writesMovies } from './promises.ts'

afterEach(() => {
  vi.unstubAllGlobals()
})

it('C01 starts the published helpers of the editors at once and rejects with the error of the browser itself [cap:GATE-527]', async () => {
  const denied = new DOMException('No permission', 'NotAllowedError'),
    asked: string[] = []
  vi.stubGlobal('navigator', {
    clipboard: {
      read: () => {
        asked.push('read')
        return Promise.reject(denied)
      },
    },
  })
  const reading = readClipboard()
  expect(asked).toEqual(['read'])
  await expect(reading).rejects.toBe(denied)
  const away = new Error('The server cannot be reached')
  const host = { ask: () => Promise.reject(away), sendFile: () => Promise.resolve('u_1') }
  await expect(pictureOfCells(host, { file: 'a_1', sheet: 's_1', rows: [1], columns: ['A'] })).rejects.toBe(away)
  await expect(writesMovies({ width: 2, height: 2, framesPerSecond: 1 }, false)).resolves.toBe(false)
  await expect(
    narration(() => undefined).attach(
      new File([], 'a.mp4'),
      () => Promise.resolve('u_1'),
      () => undefined,
    ),
  ).resolves.toBeUndefined()
})
it('C01 rests until the time is over or the file closes [cap:GATE-527]', async () => {
  const life = new Lifetime(),
    long = rested(life, 60_000)
  life.close()
  await expect(long).resolves.toBeUndefined()
  await expect(rested(new Lifetime(), 1)).resolves.toBeUndefined()
})
