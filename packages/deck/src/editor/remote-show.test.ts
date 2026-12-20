import { expect, it } from 'vitest'
import { PresentationSession } from './presentation-session.ts'
import { followShow, type PresentationChannel } from './remote-show.ts'

it('D12 only applies controls to the slide the presenter shared and stops polling after withdrawal', async () => {
  const local = new PresentationSession(), seen: string[] = [], calls: string[] = []
  local.begin(['a', 'b', 'c'], 'a', (screen) => { seen.push(screen?.slide ?? 'end') })
  let tick: (() => Promise<void>) | undefined, pending = true
  const channel: PresentationChannel = {
    write: async (command) => {
      calls.push(command.action === 'report' ? [command.action, command.screen.slide, command.rejected].join(' ') : command.action)
      return { session: 'show' }
    },
    poll: async () => ({ session: 'show', sequence: 2, ...(pending ? { pending: { action: 'next' } } : {}) }),
  }
  const close = followShow(local, channel, (work) => { tick = work }, () => { throw new Error('Unexpected disconnect') })
  await Promise.resolve()
  expect(calls).toEqual(['start'])
  await tick?.()
  expect(seen).toEqual(['a', 'b'])
  pending = false
  local.send({ action: 'previous', revision: 2 })
  pending = true
  await tick?.()
  expect(calls).toEqual(['start', 'report b false', 'report a true'])
  expect(seen).toEqual(['a', 'b', 'a'])
  close()
  close()
  await tick?.()
  expect(calls).toEqual(['start', 'report b false', 'report a true', 'close'])
})
