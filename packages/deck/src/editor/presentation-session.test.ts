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
