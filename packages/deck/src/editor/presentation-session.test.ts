import { expect, it } from 'vitest'
import { PresentationSession } from './presentation-session.ts'

it('D12 D06 only controls an authorized show, skips hidden slides, refuses stale commands and releases the host', () => {
  const session = new PresentationSession(), events: string[] = []
  expect(session.send({ revision: 0, action: 'next' })).toHaveProperty('refused')
  const leave = session.begin(['first', 'third'], 'first', (state) => { events.push(state?.slide ?? 'closed') })
  expect(session.read()).toMatchObject({ slide: 'first', next: 'third', black: false, revision: 1 })
  expect(session.send({ action: 'jump', slide: 'hidden', revision: 1 })).toHaveProperty('refused')
  expect(session.send({ action: 'next', revision: 1 })).toMatchObject({ slide: 'third', previous: 'first', revision: 2 })
  expect(session.send({ action: 'next', revision: 1 })).toHaveProperty('refused', 'changed_since')
  expect(session.send({ action: 'black', revision: 2 })).toMatchObject({ black: true })
  expect(session.send({ action: 'jump', slide: 'first', revision: 3 })).toMatchObject({ slide: 'first', black: false })
  leave()
  expect(session.read()).toHaveProperty('refused')
  expect(events).toEqual(['first', 'third', 'third', 'first', 'closed'])
  const close = session.begin(['new'], 'new', () => undefined)
  leave()
  expect(session.send({ action: 'exit', revision: 1 })).toHaveProperty('refused', 'changed_since')
  close()
})

it('D12 sends a temporary mark to the audience and refuses a mark outside the slide or on a blank screen', () => {
  const show = new PresentationSession(), paths: string[] = []
  const stop = show.begin(['first', 'second'], 'first', () => undefined, (mark) => { paths.push(mark.action) })
  expect(show.send({ action: 'laser', x: 2, y: 0, revision: 1 })).toHaveProperty('refused', 'invalid')
  expect(show.send({ action: 'laser', x: 0.2, y: 0.7, revision: 1 })).toMatchObject({ revision: 2 })
  expect(show.send({ action: 'ink', points: [{ x: 0.1, y: 0.1 }, { x: 0.5, y: 0.5 }], revision: 2 })).toMatchObject({ revision: 3 })
  expect(show.send({ action: 'erase', revision: 3 })).toMatchObject({ revision: 4 })
  show.send({ action: 'black', revision: 4 })
  expect(show.send({ action: 'laser', x: 0, y: 0, revision: 5 })).toHaveProperty('refused')
  expect(paths).toEqual(['laser', 'ink', 'erase'])
  stop()
})

it('D12 plays timed visible slides once, resumes the remainder, loops and releases queued callbacks', () => {
  const show = new PresentationSession(), alarms: (() => void)[] = [], delays: number[] = []
  let now = 0
  const close = show.begin(['one', 'three', 'four'], 'one', () => undefined, undefined, {
    duration: (slide) => slide === 'one' ? 2000 : 1000,
    now: () => now,
    after: (delay, run) => { alarms.push(run); delays.push(delay); return () => undefined },
  })
  expect(show.send({ action: 'play', revision: 1 })).toMatchObject({ playback: 'playing' })
  now = 500
  expect(show.send({ action: 'pause', revision: 2 })).toMatchObject({ playback: 'paused' })
  now = 5000
  alarms[0]?.()
  expect(show.send({ action: 'play', revision: 3 })).toMatchObject({ slide: 'one' })
  expect(delays).toEqual([2000, 1500])
  alarms[0]?.()
  alarms[1]?.()
  alarms[1]?.()
  expect(show.read()).toMatchObject({ slide: 'three', revision: 5 })
  alarms[2]?.()
  expect(show.read()).toMatchObject({ slide: 'four', revision: 6 })
  alarms[3]?.()
  expect(show.read()).toMatchObject({ slide: 'four', playback: 'stopped', revision: 7 })
  expect(show.send({ action: 'loop', revision: 7 })).toMatchObject({ playback: 'looping' })
  alarms[4]?.()
  expect(show.read()).toMatchObject({ slide: 'one', playback: 'looping' })
  expect(show.send({ action: 'next', revision: 9 })).toMatchObject({ slide: 'three', playback: 'stopped' })
  alarms[5]?.()
  expect(show.read()).toMatchObject({ slide: 'three', revision: 10 })
  show.send({ action: 'play', revision: 10 })
  close()
  alarms[6]?.()
  expect(show.read()).toHaveProperty('refused')
})
