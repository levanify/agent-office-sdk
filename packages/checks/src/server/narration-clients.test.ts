import { syntheticWave, syntheticMovie, moviePoster } from '../decks/try-deck.ts'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { openFiles, sent, given } from './changed-in-office.ts'
import { read, readDeck, type DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { agentOf, good, idIn, joins, type Caller } from './test-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { withInstalledClient } from './installed-client.ts'

type Connection = (who: Caller) => OfficeActionClient
type Surface = 'sdk' | 'http' | 'mcp'
interface Observation {
  readonly surface: Surface
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}
async function compare(surface: Surface, connect: (origin: string) => Connection) {
  const files = await openFiles()
  try {
    const { origin, office, acme: team, boss, mia } = files
    const writer = await agentOf(mia),
      client = connect(origin),
      api = client(writer)
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Narration', in: team.shared }))
    const blank = { edit: 'addSlide', where: 'end', layout: 'Blank' } satisfies DeckEdit
    await boss.edit(id, [blank, blank])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, value: unknown) => {
      if (!isRefusal(value)) throw new Error(operation + ' was accepted')
      record(operation, expected, value.refused)
    }
    const inspect = async (who: OfficeActionClient, place: string) =>
      good(await who.act('fetch', { id, what: 'content', place })).text?.[0]
    const basis = async (who: Caller, service: OfficeActionClient) => {
      const state = good(await service.act('fetch', { id, what: 'outline' }))
      return {
        id,
        baseRevision: state.revision,
        request: state.request,
        seen: [state.seen],
        changeId: who.changeId(),
        exactRevision: true,
      }
    }

    const details = { id, what: 'capabilities', place: 'deck.setMedia' } as const
    const command = good(await api.act('fetch', details)).operations?.[0]
    record(
      'discover media command',
      ['editor', 'allowed', true],
      [command?.role, command?.permission, JSON.stringify(command?.schema ?? {}).includes('poster')],
    )

    const getSlides = async () => good(await api.act('fetch', { id, what: 'outline' })).outline
    const slides = await getSlides()
    const audio = slides?.[0]?.id,
      video = slides?.[1]?.id
    if (audio === undefined || video === undefined) throw new Error('Stable slide IDs unavailable')
    const voice = await sent(writer, 'Narration.wav', syntheticWave())
    const movie = await sent(writer, 'Narration.mp4', syntheticMovie())
    const poster = await sent(writer, 'Frame.png', moviePoster)
    const insert = {
      edit: 'setMedia',
      at: audio,
      name: 'Narration',
      upload: voice,
      playback: 'automatic',
      bookmarks: [{ name: 'Second', atMs: 1000 }],
    } satisfies DeckEdit
    const edits = [
      insert,
      { ...insert, at: video, upload: movie, poster, bookmarks: [{ name: 'First', atMs: 350 }] },
    ] satisfies DeckEdit[]
    const stale = await basis(writer, api)
    await boss.edit(id, [{ edit: 'moveSlides', slides: [audio], where: 'end' }])
    refusal('order changed during review', 'changed_since', await api.act('edit', { ...stale, edits }))
    record(
      'order after move',
      [true, true],
      [(await getSlides())?.[0]?.id === video, (await getSlides())?.[1]?.id === audio],
    )
    refusal(
      'reject remote recording request',
      'invalid',
      await api.act('edit', { ...(await basis(writer, api)), edits: [{ ...insert, camera: true }] }),
    )
    const pending = good(api.prepare('edit', { ...(await basis(writer, api)), edits }))
    const attached = good(await pending.send()),
      retry = good(await pending.send())
    record(
      'single attachment on retry',
      [true, true],
      [attached.change === retry.change, attached.revision === retry.revision],
    )
    const check = async (stage: string, first: 'video' | 'audio') => {
      const returned = readDeck(await given(boss, id)).deck
      for (const kind of ['video', 'audio'] as const) {
        const name = 'Slide ' + (kind === first ? '1' : '2') + '/Narration'
        const permanent = (kind === 'video' ? video : audio) + '/Narration'
        const media = (await inspect(api, permanent))?.media
        record(
          stage + ' ' + kind + ' on permanent slide',
          [kind, 0, 2000, 'automatic', kind === 'video' ? 350 : 1000],
          [media?.kind, media?.startMs, media?.endMs, media?.playback, media?.bookmarks[0]?.atMs],
        )
        record(stage + ' ' + kind + ' by position', media, (await inspect(api, name))?.media)
        const result = read(returned, { what: 'content', role: 'editor', place: name, after: undefined, limit: 100 })
        if (isRefusal(result)) throw new Error('Missing narration in returned deck')
        record(stage + ' ' + kind + ' after export', media, result.text?.[0]?.media)
      }
    }
    await check('attached', 'video')
    const move = { edit: 'moveSlides', slides: [video], where: 'end' } satisfies DeckEdit
    const moved = good(await api.act('edit', { ...(await basis(writer, api)), edits: [move] }))
    await check('reordered', 'audio')
    const viewer = await agentOf(await joins(office, team, 'reader', 'viewer')),
      reader = client(viewer)
    record('viewer receives no track', true, (await inspect(reader, 'Slide 1/Narration'))?.media === undefined)
    refusal(
      'viewer cannot attach',
      'not_allowed',
      await reader.act('edit', { ...(await basis(viewer, reader)), edits }),
    )
    good(await api.act('undo', { of: [idIn(moved, 'change')], changeId: writer.changeId() }))
    await check('movement undone', 'video')
    const undone = good(await api.act('undo', { of: [idIn(attached, 'change')], changeId: writer.changeId() }))
    for (const slide of ['Slide 1', 'Slide 2'])
      refusal(
        'remove ' + slide + ' narration',
        'invalid',
        await api.act('fetch', { id, what: 'content', place: slide + '/Narration' }),
      )
    good(await api.act('undo', { of: [idIn(undone, 'change')], changeId: writer.changeId() }))
    await check('reattached', 'video')
    process.stdout.write('NARRATION_COMPARISON ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await files.close()
  }
}
it('D11 D06 compares narration timing by slide ID through the installed client after reorder [cap:SL-45] [cap:CMD-DECK-SET-MEDIA]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(33)
  })
}, 120000)
it('D11 D06 compares narration timing by slide ID across HTTP and MCP after reorder [cap:SL-45] [cap:CMD-DECK-SET-MEDIA]', async () => {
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
