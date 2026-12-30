import type { ActionName } from '@office/core'
import type { Reply } from '@office/server'
import { bytesAt } from '../access/marked-files.ts'
import { agentOf, good, idIn, numberIn, type Caller, type Company } from './test-office.ts'

export type Input = Readonly<Record<string, unknown>>
export interface Scene {
  readonly acme: Company
  readonly boss: Caller
  readonly who: Caller
  readonly file: string
  readonly revision: number
  readonly change: string
}
export interface Example {
  readonly input: (at: Scene) => Input | Promise<Input>
  readonly gives: Input
  readonly after: (at: Scene, reply: Reply, input: Input) => Promise<unknown>
  readonly leaves: unknown
  readonly isPersonOnly?: true
}

const waits = { status: 'waiting_for_approval' }
export const cell = (at: string, value: unknown) => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] })
export const shows = async ({ boss, file }: Scene, at = 'A1'): Promise<string> =>
  JSON.stringify((await boss.read(file, { place: `Sheet1!${at}` }))['cells'])
const holds = async (at: Scene, value: number): Promise<boolean> => (await shows(at)).includes(`"value":${value}`)
export const isListed = async ({ boss, acme }: Scene, id: string): Promise<boolean> =>
  JSON.stringify(await boss.do('search', { where: acme.shared, limit: 100 })).includes(id)
const drafted = async ({ boss, file }: Scene): Promise<string> =>
  idIn(good(await boss.tryEdit(file, [cell('A1', 5)], { draft: 'new' })), 'draft')

export const examples: { readonly [Name in ActionName]: Example & { readonly name: Name } } = {
  search: {
    name: 'search',
    input: ({ acme }) => ({ where: acme.shared, query: 'Plan' }),
    gives: {},
    after: ({ file }, reply) => Promise.resolve(JSON.stringify(reply['results']).includes(file)),
    leaves: true,
  },
  fetch: {
    name: 'fetch',
    input: ({ file }) => ({ id: file, what: 'content', place: 'Sheet1!A1' }),
    gives: {},
    after: (_at, reply) => Promise.resolve(JSON.stringify(reply['cells']).includes('"value":1')),
    leaves: true,
  },
  download: {
    name: 'download',
    input: ({ file }) => ({ id: file, format: 'csv', place: 'Sheet1' }),
    gives: {},
    after: async (_at, reply) => new TextDecoder().decode(await bytesAt(reply)).trim(),
    leaves: '1',
  },
  open: {
    name: 'open',
    input: ({ file }) => ({ id: file }),
    gives: {},
    after: ({ file }, reply) => Promise.resolve(idIn(reply, 'url').includes(file)),
    leaves: true,
  },
  upload: {
    name: 'upload',
    input: ({ acme }) => ({ name: 'new.csv', size: 3, in: acme.shared }),
    gives: { arrived: false },
    after: async ({ boss }, reply) => {
      const sent = await fetch(idIn(reply, 'url'), { method: 'PUT', body: '7,8' }),
        from = idIn(reply, 'uploadId')
      return [sent.status, typeof (await boss.do('create', { type: 'spreadsheet', title: 'Sent', from }))['id']]
    },
    leaves: [200, 'string'],
  },
  create: {
    name: 'create',
    input: ({ acme }) => ({ type: 'spreadsheet', title: 'Another plan', in: acme.shared, changeId: 'g1-another' }),
    gives: {},
    after: (at, reply) => isListed(at, idIn(reply)),
    leaves: true,
  },
  edit: {
    name: 'edit',
    input: async ({ who, file, revision }) => {
      const look = await who.read(file)
      return {
        id: file,
        baseRevision: revision,
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        edits: [cell('A1', 2)],
      }
    },
    gives: { status: 'done' },
    after: (at) => holds(at, 2),
    leaves: true,
  },
  undo: {
    name: 'undo',
    input: ({ change }) => ({ of: [change] }),
    gives: { status: 'done' },
    after: (at) => holds(at, 1),
    leaves: false,
  },
  restore: {
    name: 'restore',
    input: async ({ boss, file, revision }) => {
      const now = numberIn(await boss.edit(file, [cell('A1', 9)]))
      return { id: file, revision, baseRevision: now }
    },
    gives: { status: 'done' },
    after: (at) => holds(at, 1),
    leaves: true,
  },
  merge: {
    name: 'merge',
    input: async (at) => ({ id: at.file, draft: await drafted(at), baseRevision: at.revision }),
    gives: { status: 'merged' },
    after: (at) => holds(at, 5),
    leaves: true,
  },
  share: {
    name: 'share',
    input: ({ acme, file }) => ({
      id: file,
      change: { kind: 'give', to: `member:${acme.id}:${acme.people.called('otto')}`, role: 'editor' },
    }),
    gives: waits,
    after: async ({ boss, file, acme }, reply) => {
      const may = async (): Promise<boolean> =>
          JSON.stringify(await boss.office.settings.access(boss.key, file)).includes(acme.people.called('otto')),
        before = await may()
      good(await boss.approve(reply))
      return [before, await may()]
    },
    leaves: [false, true],
    isPersonOnly: true,
  },
  delete: {
    name: 'delete',
    input: ({ file }) => ({ id: file }),
    gives: waits,
    after: async (at, reply) => {
      const before = await isListed(at, at.file)
      good(await at.boss.approve(reply))
      return [before, await isListed(at, at.file)]
    },
    leaves: [true, false],
  },
  decide: {
    name: 'decide',
    input: async ({ boss, file }) => {
      const agent = await agentOf(boss),
        asked = good(await agent.send('delete', { id: file, changeId: agent.changeId() })),
        id = idIn(asked, 'approvalUrl').split('/').at(-1) ?? ''
      return { id, decisions: [{ item: id, choice: 'approve' }] }
    },
    gives: { status: 'done' },
    after: (at) => isListed(at, at.file),
    leaves: false,
    isPersonOnly: true,
  },
  session: {
    name: 'session',
    input: ({ file, revision }) => ({
      id: file,
      command: { action: 'join', baseRevision: revision, selection: 'Sheet1!A1' },
    }),
    gives: { status: 'selecting' },
    after: (_at, reply) => Promise.resolve(Array.isArray(reply['people'])),
    leaves: true,
  },
}
