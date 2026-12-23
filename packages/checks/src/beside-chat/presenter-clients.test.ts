import { actionClient, isRefusal, type OfficeActionClient, type presentationControl } from '@office/core'
import { notesOf, readDeck, type DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import type { z } from 'zod'
import { given } from '../server/changed-in-office.ts'
import { agentOf, idIn, joins, good, type Caller } from '../server/test-office.ts'
import { withInstalledClient } from '../server/installed-client.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

type Surface = 'sdk' | 'http' | 'mcp'
type Connection = (who: Caller) => OfficeActionClient
interface Observation {
  readonly surface: Surface
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}
const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck setSlide': '2026-12-20',
    'edit deck setNotes': '2026-12-20',
  },
  able: {},
}
async function compare(surface: Surface, connect: (origin: string) => Connection) {
  const site = await Site.open({ announced })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const writer = await agentOf(boss),
      viewer = await agentOf(await joins(site.office, team, 'reader', 'viewer')),
      other = await agentOf(await joins(site.office, team, 'peer', 'editor'))
    const client = connect(site.address),
      api = client(writer),
      limited = client(viewer)
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const denied = (operation: string, expected: string, value: unknown) => {
      if (!isRefusal(value)) throw new Error(operation + ' was accepted')
      record(operation, expected, value.refused)
    }
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Presentation', in: shared }))
    for (let i = 0; i < 3; i++) await boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
    await boss.edit(id, [
      { edit: 'setSlide', slide: 'Slide 2', hidden: true },
      { edit: 'setNotes', slide: 'Slide 1', text: 'Private draft' },
    ])
    const outline = async (service: OfficeActionClient) => good(await service.act('fetch', { id, what: 'outline' }))
    const start = await outline(api)
    const [first, hidden, final] = start.outline?.map((s) => s.id) ?? []
    if (first === undefined || hidden === undefined || final === undefined) throw new Error('Missing slide IDs')
    const request = async (who: Caller, service: OfficeActionClient) => {
      const state = await outline(service)
      return {
        id,
        changeId: who.changeId(),
        baseRevision: state.revision,
        exactRevision: true,
        request: state.request,
        seen: [state.seen],
      }
    }
    const details = { id, what: 'capabilities', place: 'deck.setNotes' } as const
    const [command] = good(await api.act('fetch', details)).operations ?? []
    record(
      'discover speaker notes',
      ['editor', 'allowed', true],
      [command?.role, command?.permission, JSON.stringify(command?.schema).includes('part')],
    )
    record('viewer discovery', 'denied', good(await limited.act('fetch', details)).operations?.[0]?.permission)
    const { page, context } = await site.as(boss, '/files/' + id)
    const opened = context.waitForEvent('page', { timeout: 10000 })
    await page.getByRole('button', { name: 'Presenter view', exact: true }).click({ timeout: 8000 })
    const audience = await opened
    const panel = page.getByRole('dialog', { name: 'Presenter view' })
    const button = (name: string) => panel.getByRole('button', { name, exact: true })
    const notes = () => panel.getByText(/^Private /).allTextContents()
    await until(notes, ['Private draft'], 6)
    const partial = { edit: 'setNotes', slide: first, text: 'revised', part: { find: 'draft' } } satisfies DeckEdit
    denied(
      'viewer cannot write notes',
      'not_allowed',
      await limited.act('edit', { ...(await request(viewer, limited)), edits: [partial] }),
    )
    denied(
      'missing note text',
      'invalid',
      await api.act('edit', { ...(await request(writer, api)), edits: [{ ...partial, part: { find: 'missing' } }] }),
    )
    const stale = await request(writer, api)
    const prepared = good(api.prepare('edit', { ...(await request(writer, api)), edits: [partial] }))
    const written = good(await prepared.send()),
      retry = good(await prepared.send())
    record(
      'one note edit on retry',
      [true, true],
      [written.revision === retry.revision, written.change === retry.change],
    )
    denied('stale note revision', 'changed_since', await api.act('edit', { ...stale, edits: [partial] }))
    const checkNote = async (stage: string, expected: string) => {
      await until(notes, [expected], 6)
      const read = { id, what: 'content', place: first + '/Notes' } as const
      const { deck } = readDeck(await given(boss, id))
      record(stage + ' presenter', [expected], await notes())
      record(stage + ' API', expected, good(await api.act('fetch', read)).text?.[0]?.text)
      record(stage + ' viewer', [], good(await limited.act('fetch', read)).text)
      record(stage + ' returned file', expected, notesOf(deck, deck.slides[0]?.path ?? ''))
      record(stage + ' audience', false, (await audience.locator('body').innerHTML()).includes('Private'))
    }
    await checkNote('after edit', 'Private revised')
    const undo = good(await api.act('undo', { of: [idIn(written, 'change')], changeId: writer.changeId() }))
    await checkNote('after undo', 'Private draft')
    good(await api.act('undo', { of: [idIn(undo, 'change')], changeId: writer.changeId() }))
    await checkNote('after redo', 'Private revised')
    const before = (await outline(api)).revision
    const inspect = (who: Caller, service: OfficeActionClient) =>
      service.act('session', { id, command: { action: 'inspect' }, changeId: who.changeId() })
    denied('local show before consent', 'not_allowed', await inspect(writer, api))
    denied(
      'agent cannot grant consent',
      'not_allowed',
      await api.act('session', {
        id,
        command: { action: 'start', allowControl: true, screen: { slide: first, black: false } },
        changeId: writer.changeId(),
      }),
    )
    const grant = page.waitForResponse((r) => r.url().endsWith('/v1/session'), { timeout: 7000 })
    await button('Allow my agents to control this show').click({ timeout: 6000 })
    record('browser grant', true, (await grant).ok())
    const live = good(await inspect(writer, api))
    if (live.screen === undefined) throw new Error('An active presentation must include the shared screen')
    const session = live.session
    record(
      'visible neighbors',
      [true, true, 'active'],
      [live.screen.slide === first, live.screen.next === final, live.status],
    )
    record('screen includes no notes', false, JSON.stringify(live.screen).includes('Private'))
    denied('viewer has no control', 'not_allowed', await inspect(viewer, limited))
    denied('other editor has no consent', 'not_allowed', await inspect(other, client(other)))
    const send = async (
      label: string,
      control: z.input<typeof presentationControl>,
      status: 'active' | 'rejected',
      slide: string,
      black: boolean,
    ) => {
      const current = good(await inspect(writer, api))
      const command = { action: 'send', session, sequence: current.sequence, control } as const
      const pending = good(api.prepare('session', { id, command, changeId: writer.changeId() }))
      const sent = good(await pending.send()),
        again = good(await pending.send())
      record(label + ' retry', ['waiting', true], [sent.status, again.sequence === sent.sequence])
      denied(label + ' stale', 'changed_since', await api.act('session', { id, command, changeId: writer.changeId() }))
      const observed = async () =>
        good(await api.act('fetch', { id, what: 'presentation', place: session })).presentation
      await until(async () => (await observed())?.status, status, 7)
      const show = await observed()
      record(label + ' report', [status, true, black], [show?.status, show?.screen.slide === slide, show?.screen.black])
      record(
        label + ' audience',
        [slide === first ? 'Slide 1' : 'Slide 3', black],
        [await audience.locator('canvas').getAttribute('aria-label'), await audience.locator('canvas').isHidden()],
      )
    }
    await send('hidden jump', { action: 'jump', slide: hidden }, 'rejected', first, false)
    await send('jump', { action: 'jump', slide: final }, 'active', final, false)
    await send('black', { action: 'black' }, 'active', final, true)
    await send('previous', { action: 'previous' }, 'active', first, false)
    await until(notes, ['Private revised'], 6)
    const revoke = page.waitForResponse((r) => r.url().endsWith('/v1/session'), { timeout: 7000 })
    await button('Stop agent control').click({ timeout: 6000 })
    record('browser revocation', true, (await revoke).ok())
    denied('after revocation', 'not_allowed', await inspect(writer, api))
    await button('End show').click()
    await panel.waitFor({ state: 'detached', timeout: 5000 })
    record('presentation preserves revision', true, (await outline(api)).revision === before)
    process.stdout.write('PRESENTER_COMPARISON ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await site.close()
  }
}
it('D11 D12 checks live private notes and audience consent from an installed client [cap:SL-46] [cap:SL-47] [cap:SL-48] [cap:CMD-DECK-SET-NOTES] [cap:ACTION-SESSION]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(47)
  })
}, 120000)
it('D11 D12 checks live private notes and audience consent over HTTP and MCP [cap:SL-46] [cap:SL-47] [cap:SL-48] [cap:CMD-DECK-SET-NOTES] [cap:ACTION-SESSION]', async () => {
  const http = await compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await compare(
    'mcp',
    (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(http).toEqual(mcp)
}, 120000)
