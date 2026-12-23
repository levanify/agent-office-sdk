import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { expect } from 'vitest'
import { z } from 'zod'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, type Caller } from './test-office.ts'

type Edit = Readonly<Record<string, unknown>> & { readonly edit: string }
export type Look = (place: string) => Promise<Readonly<Record<string, unknown>>>
interface File {
  readonly texts: () => Promise<readonly string[]>
  readonly outline: () => Promise<readonly string[]>
}
export interface Journey {
  readonly id: string
  readonly named?: string
  readonly given: readonly Edit[]
  readonly look: (at: Look, file: File) => Promise<unknown>
  readonly before: unknown
  readonly edits: readonly Edit[] | ((at: Look) => Promise<readonly Edit[]>)
  readonly after: unknown
  readonly viewer?: unknown
  readonly invalid: readonly Edit[]
  readonly relies?: { readonly mine: string; readonly theirs: string }
  readonly beside?: Edit
}
export interface Observation {
  readonly capability: string
  readonly surface: Surface
  readonly operation: string
  readonly expected: unknown
  readonly actual: unknown
}
type Surface = 'sdk' | 'http' | 'mcp'
export type Connect = (who: Caller, origin: string) => OfficeActionClient
export const connections = {
  http: (who, origin) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  mcp: (who, origin) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
} as const satisfies Readonly<Record<'http' | 'mcp', Connect>>

const Item = z.looseObject({ id: z.string(), text: z.string().optional() })
const Reply = z.looseObject({ objects: z.array(Item).optional(), revision: z.number() })
export const besides = 'Written by a person at the same time'

export async function travel(
  surface: Surface,
  connect: Connect,
  journeys: readonly Journey[],
): Promise<readonly Observation[]> {
  const files = await openFiles()
  const seen: Observation[] = []
  try {
    const { boss, mia, office, origin, acme } = files
    const readers = await Promise.all(
      (['viewer', 'commenter'] as const).map(async (role) => ({
        role,
        who: await agentOf(await joins(office, acme, role, role)),
      })),
    )
    const agent = await agentOf(boss),
      person = await agentOf(mia),
      stranger = await agentOf((await company(office, 'outside')).boss)
    const client = connect(agent, origin)
    for (const journey of journeys) {
      const record = (operation: string, expected: unknown, actual: unknown) => {
        expect(actual, `${surface} ${journey.id} ${operation}`).toEqual(expected)
        const named = journey.named === undefined ? operation : `${journey.named}: ${operation}`
        seen.push({ capability: journey.id, surface, operation: named, expected, actual })
      }
      const id = idIn(await boss.do('create', { type: 'document', title: journey.id, in: acme.shared }))
      await boss.edit(id, [...journey.given, { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Close' }] }])
      const lookOver =
        (by: OfficeActionClient, file = id): Look =>
        async (place) => {
          const item = Reply.parse(good(await by.act('fetch', { id: file, what: 'object', place }))).objects?.[0]
          if (item === undefined) throw new Error(`Nothing at ${place}`)
          return item
        }
      const texts = async (by: OfficeActionClient, file: string) =>
        (good(await by.act('fetch', { id: file, what: 'content' })).text ?? []).map((t) => t.text)
      const facts = (by = client, file = id) =>
        journey.look(lookOver(by, file), {
          texts: async () => (await texts(by, file)).filter((text) => text !== besides && text !== 'Close'),
          outline: async () =>
            (good(await by.act('fetch', { id: file, what: 'outline' })).outline ?? []).map((entry) => entry.title),
        })
      const revision = async () => good(await client.act('fetch', { id, what: 'outline' })).revision
      const command = async (by: OfficeActionClient, who: Caller, edits: readonly Edit[], place?: string) => {
        const read = good(
          await by.act('fetch', place === undefined ? { id, what: 'outline' } : { id, what: 'object', place }),
        )
        return {
          id,
          baseRevision: read.revision,
          request: read.request,
          seen: [read.seen],
          changeId: who.changeId(),
          edits: [...edits],
        }
      }
      const kept = async (by = client, file = id) => (await texts(by, file)).includes(besides)

      const edits = typeof journey.edits === 'function' ? await journey.edits(lookOver(client)) : journey.edits
      for (const edit of new Set(edits.map((e) => e.edit))) {
        const found = good(await client.act('fetch', { id, what: 'capabilities', place: `document.${edit}` }))
          .operations?.[0]
        record(
          `discover ${edit}`,
          { id: `document.${edit}`, permission: 'allowed' },
          {
            id: found?.id,
            permission: found?.permission,
          },
        )
      }
      record('inspect before', journey.before, await facts())
      const colleague = connect(person, origin)
      const mine = client.prepare('edit', await command(client, agent, edits, journey.relies?.mine))
      const start = await revision()
      const theirs = await command(
        colleague,
        person,
        [journey.beside ?? { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: besides }] }],
        journey.relies?.theirs,
      )
      const stale = await command(client, agent, edits)
      if (isRefusal(mine)) throw new Error(mine.message)
      const [first, other] = await Promise.all([mine.send(), colleague.act('edit', theirs)])
      const [made] = [good(first), good(other)],
        again = good(await mine.send())
      record(
        'keep both simultaneous edits and repeat one safely',
        { added: 2, same: true, kept: true },
        {
          added: (await revision()) - start,
          same: again.change !== undefined && again.change === made.change,
          kept: await kept(),
        },
      )
      record('inspect after', journey.after, await facts())
      const late = await client.act('edit', { ...stale, changeId: agent.changeId(), exactRevision: true })
      record('refuse a stale exact edit', 'changed_since', isRefusal(late) ? late.refused : 'accepted')
      for (const [at, wrong] of journey.invalid.entries()) {
        const answer = await client.act('edit', await command(client, agent, [...edits, wrong]))
        record(
          `refuse wrong input ${at + 1} as a whole`,
          { refused: 'invalid', added: 2 },
          { refused: isRefusal(answer) ? answer.refused : 'accepted', added: (await revision()) - start },
        )
      }
      for (const { role, who } of readers) {
        const reader = connect(who, origin)
        record(
          `${role} inspects`,
          role === 'viewer' ? (journey.viewer ?? journey.after) : journey.after,
          await facts(reader),
        )
        const answer = await reader.act('edit', await command(reader, who, edits))
        record(`${role} may not change it`, 'not_allowed', isRefusal(answer) ? answer.refused : 'accepted')
      }
      const hidden = await connect(stranger, origin).act('fetch', { id, what: 'object', place: 'Document' })
      record('hide it from another organisation', 'not_found', isRefusal(hidden) ? hidden.refused : 'shown')
      const undone = good(await client.act('undo', { of: [idIn(made, 'change')], changeId: agent.changeId() }))
      record('undo only this change', [journey.before, true], [await facts(), await kept()])
      good(await client.act('undo', { of: [idIn(undone, 'change')], changeId: agent.changeId() }))
      record('redo it', [journey.after, true], [await facts(), await kept()])
      const copy = await importCopy(boss, id, 'docx', await given(boss, id), acme.shared)
      record('open the exported DOCX', [journey.after, true], [await facts(client, copy), await kept(client, copy)])
    }
    process.stdout.write(`DOCUMENT_OBSERVATIONS ${JSON.stringify(seen)}\n`)
    return seen
  } finally {
    await files.close()
  }
}
