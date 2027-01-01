import { Buffer } from 'node:buffer'
import { giving, isRefusal, type ActionName, type Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { Schema } from 'effect'
import { Browser } from '../server/browser.ts'
import {
  agentOf,
  good,
  idIn,
  joins,
  listIn,
  numberIn,
  originOf,
  peopleOf,
  principalOf,
  isRemoved,
  type Caller,
  type Company,
} from '../server/test-office.ts'
import { filing, sends, sharesWith, takesFrom } from './marked-files.ts'
import type { RealOffice } from './office-with-real-files.ts'

export const reasons = [
  'access taken',
  'only a viewer now',
  'draft private again',
  'in the bin',
  'session ended',
  'left',
  'licence ended',
] as const
export type Reason = (typeof reasons)[number]
export interface Used {
  readonly isRefused: boolean
  readonly says: string
}
export interface Stage {
  readonly real: RealOffice
  readonly company: Company
  readonly boss: Caller
  readonly ben: Caller
  readonly file: string
}
export interface Stored {
  readonly name: string
  readonly endsWith: readonly Reason[]
  readonly make: (stage: Stage) => Promise<{ readonly use: () => Promise<Used>; readonly draft?: string }>
}

export const secret = 'Heron Quay',
  secretNumber = 48_731
const cell = (at: string, value: string | number) => [{ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }]
const answered = (answer: Reply | Refusal): Used => ({ isRefused: isRefusal(answer), says: JSON.stringify(answer) })
const at = async (url: string, how: RequestInit = {}): Promise<Used> => {
  const answer = await fetch(url, how)
  return { isRefused: answer.status !== 200, says: await answer.text() }
}
const inDraft = async (
  who: Caller,
  id: string,
  draft: string,
  edits: readonly Readonly<Record<string, unknown>>[],
): Promise<Reply> => {
  const look = await who.do('fetch', { id, what: 'outline', draft })
  return who.do('edit', {
    id,
    draft,
    baseRevision: numberIn(look),
    request: idIn(look, 'request'),
    seen: [idIn(look, 'seen')],
    edits,
  })
}
async function reviewed(
  { boss, ben, file }: Stage,
  also: readonly Readonly<Record<string, unknown>>[] = [],
): Promise<string> {
  const draft = idIn(await boss.edit(file, [...cell('B2', secretNumber), ...also], { draft: 'new' }), 'draft')
  await ben.edit(file, cell('B2', 62))
  await boss.do('merge', { id: file, draft, baseRevision: numberIn(await boss.read(file)) })
  return draft
}
async function said(
  who: Caller,
  name: ActionName,
  input: Readonly<Record<string, unknown>>,
): Promise<{ readonly first: Reply; readonly use: () => Promise<Used> }> {
  const whole = { changeId: who.changeId(), ...input },
    first = good(await who.send(name, whole))
  return { first, use: async () => answered(await who.send(name, whole)) }
}
async function edits(who: Caller, id: string, value: string | number, more: Readonly<Record<string, unknown>> = {}) {
  const look = await who.do('fetch', { id, what: 'outline' })
  return said(who, 'edit', {
    id,
    baseRevision: numberIn(look),
    request: idIn(look, 'request'),
    seen: [idIn(look, 'seen')],
    edits: cell('A5', value),
    ...more,
  })
}
const asks = async (who: Caller, name: ActionName, input: Readonly<Record<string, unknown>>): Promise<string> =>
  idIn(good(await who.send(name, { changeId: who.changeId(), ...input })), 'approvalUrl')
    .split('/')
    .at(-1) ?? ''
const yes = async (who: Caller, id: string): Promise<Used> =>
  answered(await who.send('decide', { id, decisions: [{ item: id, choice: 'approve' }], changeId: who.changeId() }))
const opens = async ({ real }: Stage, who: Caller, source: string): Promise<Used> => {
  const page = await new Browser(real.origin).get(`/v1/sources/${source}`, who.shows)
  return { isRefused: page.status !== 200, says: page.text }
}
const cite = (upload: string) => [{ edit: 'citeSource', at: 'Sheet1!C2', upload, quote: '60', page: 1 }]
const always: readonly Reason[] = ['access taken', 'in the bin', 'session ended', 'left'],
  asEditor: readonly Reason[] = [...always, 'only a viewer now']

export const storedThings: readonly Stored[] = [
  {
    name: 'the address of a download',
    endsWith: asEditor,
    make: async ({ ben, file }) => {
      const url = idIn(await ben.do('download', { id: file, format: 'office' }), 'url')
      return { use: () => at(url) }
    },
  },
  {
    name: 'the address of a download of a draft',
    endsWith: [...asEditor, 'draft private again'],
    make: async (stage) => {
      const draft = await reviewed(stage),
        url = idIn(await stage.ben.do('download', { id: stage.file, draft, format: 'office' }), 'url')
      return { draft, use: () => at(url) }
    },
  },
  {
    name: 'the address of an upload',
    endsWith: ['session ended', 'left', 'licence ended'],
    make: async ({ ben }) => {
      const url = idIn(await ben.do('upload', { name: 'a.pdf', size: 3 }), 'url')
      return {
        use: () =>
          at(url, { method: 'PUT', body: Buffer.from('abc'), headers: { 'content-type': 'application/octet-stream' } }),
      }
    },
  },
  {
    name: 'a file that arrived and was not used yet',
    endsWith: ['session ended', 'left', 'licence ended'],
    make: async ({ ben }) => {
      const upload = await sends(ben, 'a.pdf', filing(1)),
        id = idIn(await ben.do('create', { type: 'spreadsheet', title: 'Own' }))
      return { use: async () => answered(await ben.tryEdit(id, cite(upload))) }
    },
  },
  {
    name: 'an edit that waits for a yes',
    endsWith: [...asEditor, 'licence ended'],
    make: async ({ ben, file }) => {
      const source = idIn(await ben.do('create', { type: 'spreadsheet', title: secret }))
      await ben.edit(source, cell('A1', secretNumber))
      const look = await ben.do('fetch', { id: file, what: 'outline' }),
        waits = await asks(ben, 'edit', {
          id: file,
          baseRevision: numberIn(look),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          edits: [{ edit: 'linkTo', at: 'Sheet1!E1', artifact: source, address: 'Sheet1!A1' }],
        })
      return { use: () => yes(ben, waits) }
    },
  },
  {
    name: 'the page of an approval',
    endsWith: always,
    make: async ({ ben, file, real }) => {
      const source = idIn(await ben.do('create', { type: 'spreadsheet', title: 'Own' }))
      await ben.edit(source, cell('A1', 1))
      const look = await ben.do('fetch', { id: file, what: 'outline' }),
        waits = await asks(ben, 'edit', {
          id: file,
          baseRevision: numberIn(look),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          edits: [{ edit: 'linkTo', at: 'Sheet1!E1', artifact: source, address: 'Sheet1!A1' }],
        })
      return {
        use: async () => {
          const page = await new Browser(real.origin).get(`/v1/approvals/${waits}`, ben.shows)
          return { isRefused: page.status !== 200, says: page.text }
        },
      }
    },
  },
  {
    name: 'the reply of an edit',
    endsWith: asEditor,
    make: async ({ ben, boss, file }) => {
      await boss.edit(file, cell('A5', secret))
      return { use: (await edits(ben, file, 1)).use }
    },
  },
  {
    name: 'the reply of an edit in a draft',
    endsWith: asEditor,
    make: async ({ ben, boss, file }) => {
      await boss.edit(file, cell('A5', secret))
      return { use: (await edits(ben, file, 1, { draft: 'new' })).use }
    },
  },
  {
    name: 'the reply of a create',
    endsWith: ['access taken', 'session ended', 'left'],
    make: async ({ ben, company }) => ({
      use: (await said(ben, 'create', { type: 'spreadsheet', title: 'Quarter', in: company.shared })).use,
    }),
  },
  {
    name: 'the reply of an undo',
    endsWith: asEditor,
    make: async ({ ben, boss, file }) => {
      await boss.edit(file, cell('A5', secret))
      const { first } = await edits(ben, file, 1)
      return { use: (await said(ben, 'undo', { of: [idIn(first, 'change')] })).use }
    },
  },
  {
    name: 'the reply of a restore',
    endsWith: asEditor,
    make: async ({ ben, boss, file }) => {
      await boss.edit(file, cell('A5', secret))
      const before = numberIn(await ben.read(file))
      await edits(ben, file, 1)
      return { use: (await said(ben, 'restore', { id: file, revision: before, baseRevision: before + 1 })).use }
    },
  },
  {
    name: 'the reply of a merge',
    endsWith: asEditor,
    make: async ({ ben, boss, file }) => {
      await boss.edit(file, cell('A5', secret))
      const draft = idIn((await edits(ben, file, 1, { draft: 'new' })).first, 'draft')
      return { use: (await said(ben, 'merge', { id: file, draft, baseRevision: numberIn(await ben.read(file)) })).use }
    },
  },
  {
    name: 'the reply of a suggestion in a review',
    endsWith: ['access taken', 'in the bin', 'only a viewer now', 'draft private again', 'left'],
    make: async (stage) => {
      const draft = await reviewed(stage),
        agent = await agentOf(stage.ben),
        [item] = listIn(
          await agent.do('fetch', { id: stage.file, what: 'draft', draft }),
          'clashes',
          giving({ item: Schema.String }),
        )
      return {
        draft,
        use: (
          await said(agent, 'decide', {
            id: draft,
            decisions: [{ item: item?.item ?? '', choice: 'main', why: 'It is newer' }],
          })
        ).use,
      }
    },
  },
  {
    name: 'a filing that the file cites',
    endsWith: always,
    make: async (stage) => {
      const pdf = await sends(stage.boss, 'a.pdf', filing(1))
      await stage.boss.edit(stage.file, cite(pdf))
      return { use: () => opens(stage, stage.ben, pdf) }
    },
  },
  {
    name: 'a filing that only an older version cites',
    endsWith: asEditor,
    make: async (stage) => {
      const { boss, file } = stage,
        pdf = await sends(boss, 'a.pdf', filing(1)),
        its = await boss.edit(file, cite(pdf))
      await boss.do('undo', { of: [idIn(its, 'change')] })
      return { use: () => opens(stage, stage.ben, pdf) }
    },
  },
  {
    name: 'a filing that a draft cites',
    endsWith: [...asEditor, 'draft private again'],
    make: async (stage) => {
      const pdf = await sends(stage.boss, 'a.pdf', filing(1)),
        draft = await reviewed(stage, cite(pdf))
      return { draft, use: () => opens(stage, stage.ben, pdf) }
    },
  },
  {
    name: 'an entry of the search',
    endsWith: ['access taken', 'in the bin', 'session ended', 'left'],
    make: async ({ ben, boss, file }) => {
      await boss.edit(file, cell('A7', secret))
      return {
        use: async () => {
          const found = await ben.send('search', { query: secret })
          return isRefusal(found)
            ? answered(found)
            : {
                isRefused: !JSON.stringify(found['results'] ?? []).includes(file),
                says: JSON.stringify(found['results'] ?? []),
              }
        },
      }
    },
  },
]

export async function stageFor(real: RealOffice, whole: Company, name: string): Promise<Stage> {
  const company = {
    ...whole,
    shared: good(await real.office.settings.addWorkspace(whole.boss.key, `Deal of ${name}`, 'UTC')).id,
  }
  const { boss } = company,
    ben = await joins(real.office, company, name, 'editor'),
    file = idIn(await boss.do('create', { type: 'spreadsheet', title: secret, in: company.shared }))
  await boss.edit(file, cell('B2', 60))
  return { real, company, boss, ben, file }
}
export const takesAway: Readonly<
  Record<Exclude<Reason, 'licence ended'>, (stage: Stage, draft: string | undefined) => Promise<void>>
> = {
  'access taken': async ({ boss, ben, company }) => {
    await takesFrom(boss, company.shared, await principalOf(ben))
  },
  'only a viewer now': async ({ boss, ben, company }) => {
    await sharesWith(boss, company.shared, await principalOf(ben), 'viewer')
  },
  'draft private again': async ({ boss, file }, draft) => {
    await inDraft(boss, file, draft ?? '', cell('D9', 1))
  },
  'in the bin': async ({ boss, file }) => {
    good(await boss.approve(await boss.send('delete', { id: file, changeId: boss.changeId() })))
  },
  'session ended': async ({ real, ben }) => {
    const people = peopleOf(real.office),
      { person } = good(await real.office.settings.me(ben.key)),
      identity = people.identity.bind(people)
    const out = await real.office.http.request('/access/signout', {
      method: 'POST',
      headers: { origin: originOf(real.office), ...ben.shows },
    })
    if (out.status !== 303) throw new Error(`Signing out answered ${out.status}`)
    const signedOutAt = new Date().toISOString()
    people.identity = async (id) => {
      const its = await identity(id)
      return its === null || id !== person.id ? its : { ...its, signedOutAt }
    }
  },
  left: async ({ boss, ben }) => {
    await isRemoved(boss, ben)
  },
}
