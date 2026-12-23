import { join } from 'node:path'
import { type OfficeActionClient } from '@office/core'
import { ownList, startServer, type Office } from '@office/server'
import { expect } from 'vitest'
import { z } from 'zod'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, type Caller } from './test-office.ts'

type Connect = (who: Caller) => OfficeActionClient
type Edit = { readonly edit: string; readonly [key: string]: unknown }
const rejected = z.object({ refused: z.string() })
type Observe = (operation: string, expected: unknown, actual: unknown) => void

export async function layoutHost(
  surface: 'sdk' | 'http' | 'mcp',
  via: (origin: string) => Connect,
  names: readonly string[],
) {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const address = 'http://127.0.0.1:' + port,
    current = await ownList()
  const declared = Object.fromEntries(
    ['addFrame', 'reparentFrame', ...names].map((name) => ['edit board ' + name, '2026-12-21']),
  )
  const start = async () =>
    (
      await startServer({
        database: { owner: place.database.owner, password: place.database.password },
        files: join(place.folder, 'files'),
        record: join(place.folder, 'record'),
        host: '127.0.0.1',
        address,
        port,
        boardFrames: true,
        announced: { ...current, announced: { ...current.announced, ...declared } },
      })
    ).office
  let service: Office | undefined
  const close = async () => {
    await service?.close()
    await place.drop()
  }
  try {
    service = await start()
    const team = await company(service, 'layout'),
      editor = await agentOf(team.boss)
    const viewer = await agentOf(await joins(service, team, 'reader', 'viewer')),
      second = await agentOf(await joins(service, team, 'other', 'editor'))
    const outsider = await agentOf((await company(service, 'separate')).boss)
    const connect = via(address)
    const client = (who: Caller) => {
      if (!service) throw Error('Missing open service')
      return connect(who.on(service))
    }
    const rows: {
      readonly surface: string
      readonly operation: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    const record: Observe = (operation, expected, actual) => {
      expect(actual).toEqual(expected)
      rows.push({ surface, operation, expected, actual })
    }
    const id = idIn(await team.boss.do('create', { type: 'board', title: 'Layout', in: team.shared }))
    const inspect = async () => good(await client(viewer).act('fetch', { id, what: 'object' }))
    const proposal = async (who: Caller, edit: Edit, ...more: readonly Edit[]) => {
      const view = good(await client(who).act('fetch', { id, what: 'outline' }))
      return {
        id,
        request: view.request,
        seen: [view.seen],
        baseRevision: view.revision,
        exactRevision: true,
        edits: [edit, ...more],
        changeId: who.changeId(),
      }
    }
    async function apply(edit: Edit, invalid: Edit, revision: number, ...more: readonly Edit[]) {
      const name = edit.edit,
        operation = 'board.' + name
      const ask = { id, what: 'capabilities', place: operation } as const
      const entry = good(await client(editor).act('fetch', ask)).operations?.[0]
      const readOnly = good(await client(viewer).act('fetch', ask)).operations?.[0]
      record(
        name + ' discovery',
        [operation, 'allowed', true, 'denied'],
        [entry?.id, entry?.permission, entry?.schema !== undefined, readOnly?.permission],
      )
      record(name + ' tenant', 'not_found', rejected.parse(await client(outsider).act('fetch', ask)).refused)
      const before = await inspect()
      record(
        name + ' viewer',
        'not_allowed',
        rejected.parse(await client(viewer).act('edit', await proposal(viewer, edit, ...more))).refused,
      )
      record(
        name + ' invalid',
        'invalid',
        rejected.parse(await client(editor).act('edit', await proposal(editor, invalid))).refused,
      )
      const after = await inspect()
      expect(after.objects).toEqual(before.objects)
      expect(after.revision).toBe(before.revision)
      const stale = await proposal(second, edit, ...more)
      const pending = good(client(editor).prepare('edit', await proposal(editor, edit, ...more)))
      const saved = good(await pending.send()),
        again = good(await pending.send()),
        change = idIn(saved, 'change')
      record(name + ' retry', [revision, revision, true], [saved.revision, again.revision, again.change === change])
      record(name + ' competing edit', 'changed_since', rejected.parse(await client(second).act('edit', stale)).refused)
      return async () => {
        const undo = good(await client(editor).act('undo', { of: [change], changeId: editor.changeId() }))
        record(name + ' undo', 'done', undo.status)
        expect((await inspect()).objects).toEqual(before.objects)
      }
    }
    return {
      record,
      apply,
      attempt: async (first: Edit, ...rest: readonly Edit[]) =>
        client(editor).act('edit', await proposal(editor, first, ...rest)),
      secondAttempt: async (first: Edit, ...rest: readonly Edit[]) =>
        client(second).act('edit', await proposal(second, first, ...rest)),
      actorId: async () => {
        if (!service) throw Error('Missing open service')
        return good(await service.settings.me(team.boss.key)).person.id
      },
      inspect,
      outsideRead: async (place: string) =>
        rejected.parse(await client(outsider).act('fetch', { id, what: 'object', place })).refused,
      mediaAt: async (place: string) => good(await client(viewer).act('fetch', { id, what: 'object', place })),
      uploadImage: async (data: Uint8Array, foreign: boolean) => {
        const sender = foreign ? outsider : editor
        const result = good(
          await client(sender).act('upload', { name: 'Badge.bmp', size: data.length, changeId: sender.changeId() }),
        )
        const response = await fetch(idIn(result, 'url'), {
          method: 'PUT',
          body: new Uint8Array(data),
          headers: { 'content-type': 'application/octet-stream' },
        })
        expect(response.status).toBe(200)
        return result.uploadId
      },
      exportMedia: async (place: string) => {
        const result = good(await client(viewer).act('download', { id, format: 'office', place }))
        const response = await fetch(idIn(result, 'url'))
        expect(response.status).toBe(200)
        return { bytes: new Uint8Array(await response.arrayBuffer()), warnings: result.notExact ?? [] }
      },
      close,
      seed: (edits: readonly Edit[]) => team.boss.edit(id, edits),
      restart: async () => {
        await service?.close()
        service = await start()
      },
      finish: (tag: string) => {
        process.stdout.write(tag + ' ' + JSON.stringify(rows) + '\n')
        return rows.map((r) => r.actual)
      },
    }
  } catch (error) {
    await close()
    throw error
  }
}
