import { syntheticMovie, moviePoster } from '../decks/try-deck.ts'
import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { joinedTypes } from '@office/server'
import type { DeckEdit } from '@office/deck'
import { expect, it } from 'vitest'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'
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
  const types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
    place = await makePlace()
  const probe = openOffice(place),
    { port } = await probe.listen({ port: 0 })
  await probe.close()
  const origin = 'http://127.0.0.1:' + port,
    client = connect(origin)
  let office = openOffice(place, { types, origin })
  try {
    await office.listen({ port })
    const team = await company(office, 'acme'),
      editor = await joins(office, team, 'clara', 'editor')
    const writer = await agentOf(editor),
      api = client(writer)
    const id = idIn(await team.boss.do('create', { type: 'deck', title: 'Movie', in: team.shared }))
    const slide = 'Slide 1',
      placeName = slide + '/Video'
    await team.boss.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
    const observations: Observation[] = []
    const record = (operation: string, expected: unknown, actual: unknown) => {
      expect(actual).toEqual(expected)
      observations.push({ surface, operation, expected, actual })
    }
    const refusal = (operation: string, expected: string, value: unknown) => {
      if (!isRefusal(value)) throw new Error(operation + ' was accepted')
      record(operation, expected, value.refused)
    }
    const read = async (who: OfficeActionClient, place: string) =>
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

    const send = async (who: Caller, via: OfficeActionClient, name: string, bytes: Uint8Array) => {
      const sent = good(await via.act('upload', { name, size: bytes.length, changeId: who.changeId() }))
      const response = await fetch(idIn(sent, 'url'), {
        method: 'PUT',
        body: Buffer.from(bytes),
        headers: { 'content-type': 'application/octet-stream' },
      })
      record('upload ' + name, 200, response.status)
      return idIn(sent, 'uploadId')
    }
    const upload = await send(writer, api, 'Movie.mp4', syntheticMovie())
    const poster = await send(writer, api, 'Poster.png', moviePoster)
    const insert = {
      edit: 'setMedia',
      at: slide,
      name: 'Video',
      upload,
      poster,
      position: { x: 20, y: 30, width: 640, height: 360, rotation: 0, flipH: false, flipV: false },
    } satisfies DeckEdit
    const cues = [{ name: 'Beat', atMs: 500 }]
    const clip = {
      startMs: 250,
      endMs: 1600,
      fadeInMs: 120,
      fadeOutMs: 100,
      bookmarks: cues,
      playback: 'automatic',
    } as const
    const trim = { edit: 'setMedia', at: placeName, ...clip } satisfies DeckEdit
    const changes = [insert, trim]
    const peer = await agentOf(team.boss),
      other = client(peer)
    refusal(
      'different uploader',
      'invalid',
      await other.act('edit', { ...(await basis(peer, other)), edits: [insert] }),
    )
    const otherPoster = await send(peer, other, 'Other.png', moviePoster)
    refusal(
      'poster belongs to another editor',
      'invalid',
      await api.act('edit', { ...(await basis(writer, api)), edits: [{ ...insert, poster: otherPoster }] }),
    )
    refusal(
      'movie belongs to another editor',
      'invalid',
      await other.act('edit', { ...(await basis(peer, other)), edits: [{ ...insert, poster: otherPoster }] }),
    )
    const before = await basis(writer, api)
    refusal(
      'bookmark on excluded end',
      'invalid',
      await api.act('edit', { ...before, edits: [insert, { ...trim, endMs: 500 }] }),
    )
    record('failed batch retains revision', true, (await basis(writer, api)).baseRevision === before.baseRevision)
    const stale = await basis(writer, api)
    await team.boss.edit(id, [{ edit: 'setNotes', slide, text: 'Presenter copy' }])
    refusal('stale insertion', 'changed_since', await api.act('edit', { ...stale, edits: changes }))
    const pending = good(api.prepare('edit', { ...(await basis(writer, api)), edits: changes }))
    const first = good(await pending.send()),
      retry = good(await pending.send())
    record(
      'retry returns one revision and change',
      [true, true],
      [retry.revision === first.revision, retry.change === first.change],
    )
    const inspect = async (service: OfficeActionClient, stage: string) => {
      const track = (await read(service, placeName))?.media
      record(stage + ' source', ['video', 'video/mp4', 2000], [track?.kind, track?.format, track?.durationMs])
      record(
        stage + ' independent poster',
        ['image/png', 96, 54],
        track?.kind === 'video' ? [track.poster, track.width, track.height] : [],
      )
      record(stage + ' playback', ['automatic', 250, 1600], [track?.playback, track?.startMs, track?.endMs])
      record(stage + ' fades', [120, 100], [track?.fadeInMs, track?.fadeOutMs])
      record(stage + ' cue', cues, track?.bookmarks)
    }
    await inspect(api, 'saved')
    await place.database.ask(
      "update upload set arrived_at = arrived_at - interval '2 days', ends_at = ends_at - interval '2 days' where id in ($1,$2)",
      [insert.upload, insert.poster],
    )
    await office.care.clean()
    refusal(
      'expired upload',
      'invalid',
      await api.act('edit', { ...(await basis(writer, api)), edits: [{ ...insert, name: 'Expired' }] }),
    )
    await inspect(api, 'after upload cleanup')
    await office.close()
    office = openOffice(place, { types, origin })
    await office.listen({ port })
    const back = await agentOf(editor.on(office)),
      live = client(back)
    await inspect(live, 'after restart')
    const outsider = client(await agentOf((await company(office, 'outside')).boss))
    refusal(
      'foreign organization read',
      'not_found',
      await outsider.act('fetch', { id, what: 'content', place: placeName }),
    )
    const shared = { ...team, boss: team.boss.on(office) }
    const viewer = await agentOf(await joins(office, shared, 'reader', 'viewer')),
      reader = client(viewer)

    record('viewer poster only', true, (await read(reader, placeName))?.media === undefined)
    record('viewer discovery', 'denied', good(await reader.act('fetch', details)).operations?.[0]?.permission)
    refusal(
      'viewer cannot trim',
      'not_allowed',
      await reader.act('edit', { ...(await basis(viewer, reader)), edits: [trim] }),
    )
    const undo = good(await live.act('undo', { of: [idIn(first, 'change')], changeId: back.changeId() }))
    refusal('undo removes clip', 'invalid', await live.act('fetch', { id, what: 'content', place: placeName }))
    good(await live.act('undo', { of: [idIn(undo, 'change')], changeId: back.changeId() }))
    await inspect(live, 'after redo')
    process.stdout.write('MOVIE_COMPARISON ' + JSON.stringify(observations) + '\n')
    return observations.map((o) => o.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
it('D11 D06 compares video and poster ownership through the installed client after restart [cap:SL-43] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', async () => {
  await withInstalledClient(async (connect) => {
    expect(await compare('sdk', () => connect)).toHaveLength(37)
  })
}, 120000)
it('D11 D06 compares video and poster ownership across HTTP and MCP after restart [cap:SL-43] [cap:SL-44] [cap:CMD-DECK-SET-MEDIA]', async () => {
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
