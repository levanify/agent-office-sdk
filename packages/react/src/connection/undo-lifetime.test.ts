import { Effect } from 'effect'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { Connection } from './connection.ts'
import type { Answered, Door } from './door.ts'
import { Office } from './office.ts'
import { publishedConnection } from './published-connection.ts'
import { promised } from './page-runner.ts'

const answered = (reply: object): Answered => ({
  status: 200,
  header: () => undefined,
  text: () => JSON.stringify(reply),
  bytes: new Uint8Array(),
})
const unused = (): never => {
  throw new Error('No editor needed for undo')
}
const unopened = Effect.sync(unused)

function mounted() {
  let person = 'first'
  const sent: string[] = []
  const door: Door = {
    ask: ({ path, body }) => {
      sent.push(path)
      if (path === '/v1/me')
        return Effect.succeed(
          answered({
            person: { id: person, name: person, colour: '#000' },
            organisation: { id: 'o_1', name: 'One' },
            administrator: false,
            generation: 'g1',
          }),
        )
      if (path === '/access/signout') return Effect.succeed(answered({}))
      if (path !== '/v1/undo') throw new Error('Unexpected action')
      const outcome = String(body).includes('q_review')
        ? { status: 'needs_review', reviewUrl: '/review/a_1?draft=d_1' }
        : { status: 'waiting_for_approval', approvalUrl: '/approve/p_' + sent.length }
      return Effect.succeed(answered({ ...outcome, request: 'q_undo', generation: 'g1', seen: 'q_undo.1' }))
    },
    dial: unused,
    whenBack: () => () => undefined,
  }
  const office = new Office({ server: 'http://localhost' })
  const connection = Office.connected(
    office,
    (host) => new Connection(host, door, () => ({ spreadsheet: unopened, deck: unopened, document: unopened })),
    publishedConnection,
  )
  const next = async () => {
    person = 'second'
    await promised(connection.session.again)
  }
  const waiting = async (request: string) => {
    const outcome = office.takeBack(request)
    await vi.advanceTimersByTimeAsync(0)
    const [question] = connection.toApprove.view()
    if (question === undefined) throw new Error('Expected an approval question')
    return { outcome, question }
  }
  return { office, connection, sent, next, waiting }
}

beforeEach(() => {
  vi.useFakeTimers()
  vi.stubGlobal('document', { visibilityState: 'visible' })
})
afterEach(() => {
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

it('U08 settles an unanswered undo as left on sign-out or person replacement [cap:WORK-K1] [cap:ACTION-UNDO]', async () => {
  for (const leave of ['sign out', 'replace']) {
    const { connection, next, sent, waiting } = mounted()
    await promised(connection.session.who)
    const { outcome, question } = await waiting('q_old')
    expect(await Promise.race([outcome, Promise.resolve('pending')])).toBe('pending')
    if (leave === 'sign out') await promised(connection.signOut)
    else await next()
    await vi.advanceTimersByTimeAsync(0)
    expect(connection.toApprove.view()).toEqual([])
    expect(sent).toEqual(['/v1/me', '/v1/undo', leave === 'sign out' ? '/access/signout' : '/v1/me'])
    expect(await Promise.race([outcome, Promise.resolve('pending')])).toBe('left')
    question.after()
    await vi.advanceTimersByTimeAsync(0)
    expect(connection.sayings.view()).toEqual([])
  }
})

it('P04 isolates a late approval callback from the next caller and keeps active undo outcomes [cap:WORK-K1] [cap:ACTION-UNDO]', async () => {
  const { connection, office, next, waiting } = mounted()
  await promised(connection.session.who)
  const old = await waiting('q_old')
  await next()
  const current = await waiting('q_current')
  old.question.after()
  await vi.advanceTimersByTimeAsync(0)
  expect(connection.sayings.view()).toEqual([])
  expect(await old.outcome).toBe('left')
  expect(connection.toApprove.view()).toEqual([current.question])
  connection.answered(current.question.ids)
  current.question.left()
  expect(await current.outcome).toBe('left')
  const active = await waiting('q_active')
  connection.answered(active.question.ids)
  active.question.after()
  expect(await active.outcome).toBe('done')
  expect(connection.sayings.view()).toHaveLength(1)
  expect(await office.takeBack('q_review')).toBe('needs_review')
  expect(office.view().screen).toEqual({ at: 'review', file: 'a_1', draft: 'd_1' })
})
