import { Buffer } from 'node:buffer'
import { isRefusal, type Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { Schema } from 'effect'
import type { RealOffice } from '../access/office-with-real-files.ts'
import { bytesAt, filing } from '../access/marked-files.ts'
import { inOffice } from './changed-in-office.ts'
import { filled, type Fields, type Known, type Step, type Task, type Truth, type Who } from './finance-tasks.ts'
import { Item, itemsIn, linesOf, remarksOf, savedParts, sourcesOf, stateOf } from './task-states.ts'
import { agentOf, good, idIn, joins, listIn, numberIn, whomOf, type Caller, type Company } from './test-office.ts'

const png = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
)
const reading = ['search', 'fetch', 'download', 'open'],
  rests = ['edit', 'merge', 'restore'],
  Waiting = Schema.Array(Schema.Struct({ id: Schema.String })),
  Draft = Schema.Array(
    Schema.Struct({ id: Schema.String, state: Schema.Literals(['private', 'review', 'merged', 'closed']) }),
  )
export interface Firm {
  readonly real: RealOffice
  readonly its: Company
  readonly people: Readonly<Record<Who, Caller>>
  readonly principals: Readonly<Record<Who, string>>
}
export async function firmFor(real: RealOffice, its: Company): Promise<Firm> {
  const mia = await joins(real.office, its, 'mia', 'editor'),
    omar = await joins(real.office, its, 'omar')
  return {
    real,
    its,
    people: { boss: its.boss, mia, omar },
    principals: { boss: whomOf(its, 'boss'), mia: whomOf(its, 'mia'), omar: whomOf(its, 'omar') },
  }
}

export class TaskRun {
  readonly #firm: Firm
  readonly #agent: Caller
  readonly #task: Task
  readonly #known = new Map<string, unknown>()
  readonly #types = new Map<string, string>()
  readonly #last = { request: '', seen: '' }
  readonly #replies: unknown[] = []
  private constructor(firm: Firm, agent: Caller, task: Task) {
    this.#firm = firm
    this.#agent = agent
    this.#task = task
  }
  static async begin(firm: Firm, through: (agent: Caller) => Caller, task: Task): Promise<TaskRun> {
    const run = new TaskRun(firm, through(await agentOf(firm.people.boss)), task)
    for (const [who, principal] of Object.entries(firm.principals)) run.#known.set(who, { principal })
    run.#knows('shared', firm.its.shared, 'workspace')
    for (const step of task.given) await run.#carries({ by: 'boss', ...step })
    run.#last.request = ''
    run.#known.set('before', Object.fromEntries(await run.#revisions()))
    run.#replies.length = 0
    return run
  }
  get replies(): readonly unknown[] {
    return this.#replies
  }
  get known(): Known {
    return Object.fromEntries(this.#known)
  }
  #knows(key: string, id: string, type: string): void {
    this.#known.set(key, id)
    this.#types.set(key, type)
  }
  #id(key: string): string {
    const id = this.#known.get(key)
    if (typeof id !== 'string') throw new Error(`Nothing is known as ${key}`)
    return id
  }
  async #revisions(): Promise<readonly (readonly [string, number])[]> {
    const all: [string, number][] = []
    for (const [key, type] of this.#types)
      if (['spreadsheet', 'deck', 'document'].includes(type))
        all.push([key, numberIn(await this.#firm.people.boss.do('fetch', { id: this.#id(key) }))])
    return all
  }
  async #sends(who: Caller | undefined, name: Parameters<Caller['send']>[0], input: Fields): Promise<Reply | Refusal> {
    const agent = who ?? this.#agent,
      { request, seen } = this.#last,
      said = who !== undefined || request === '' ? {} : { request, seen: [seen] }
    let rest: Fields = {}
    if (rests.includes(name) && input['baseRevision'] === undefined) {
      const look = good(
        await agent.send('fetch', {
          id: input['id'],
          what:
            name === 'edit' && input['edits'] !== undefined && String(input['id']).startsWith('w_')
              ? 'items'
              : 'outline',
          ...said,
          ...(name === 'edit' && input['draft'] !== undefined && input['draft'] !== 'new'
            ? { draft: input['draft'] }
            : {}),
        }),
      )
      rest = {
        baseRevision: numberIn(look),
        ...(name === 'edit' ? { request: idIn(look, 'request'), seen: [idIn(look, 'seen')] } : {}),
      }
    }
    return agent.send(name, {
      ...said,
      ...rest,
      ...(reading.includes(name) ? {} : { changeId: agent.changeId() }),
      ...input,
    })
  }
  async #acts(
    by: Who | undefined,
    name: Parameters<Caller['send']>[0],
    input: Fields,
    refused?: string,
  ): Promise<Reply> {
    const reply = await this.#sends(
      by === undefined ? undefined : this.#firm.people[by],
      name,
      Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(filled(input, this.known)),
    )
    if (by === undefined) this.#replies.push({ name, reply })
    if (refused !== undefined) {
      if (isRefusal(reply) && reply.refused === refused) return {}
      throw new Error(`${name} was to be refused as ${refused}, and it said ${JSON.stringify(reply).slice(0, 300)}`)
    }
    const its = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(good(reply))
    if (by === undefined) {
      this.#last.request = idIn(its, 'request')
      this.#last.seen = idIn(its, 'seen')
    }
    if (its['status'] !== 'waiting_for_approval' || (by === undefined && this.#task.personSays === 'no')) return its
    return {
      ...its,
      ...Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
        good(await this.#firm.people[by ?? 'boss'].approve(its)),
      ),
    }
  }
  async #carries(step: Step, refused?: string): Promise<void> {
    if ('refused' in step) {
      await this.#carries(step.step, step.refused)
      return
    }
    const { by } = step
    if ('makes' in step) {
      const { makes, type, title, edits = [] } = step,
        made = await this.#acts(by, 'create', { type, title, in: step.in ?? '{shared}' }, refused)
      this.#knows(makes, idIn(made), type)
      if (edits.length > 0) await this.#acts(by, 'edit', { id: `{${makes}}`, edits })
    } else if ('sends' in step) {
      const { sends, name, what } = step,
        bytes =
          what === 'filing'
            ? filing(3)
            : what === 'picture'
              ? png
              : inOffice(
                  await bytesAt(
                    Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
                      this.#known.get(what.downloaded),
                    ),
                  ),
                  (text) => text.replaceAll(...what.changed),
                )
      const sent = await this.#acts(by, 'upload', { name, size: bytes.length }),
        answer = await fetch(idIn(sent, 'url'), {
          method: 'PUT',
          body: Buffer.from(bytes),
          headers: { 'content-type': 'application/octet-stream' },
        })
      if (answer.status !== 200) throw new Error(`${answer.status}: ${await answer.text()}`)
      this.#knows(sends, idIn(sent, 'uploadId'), 'upload')
    } else if ('edits' in step) {
      const { of, edits, draft, as } = step,
        reply = await this.#acts(
          by,
          'edit',
          { id: `{${of}}`, edits, ...(draft === undefined ? {} : { draft }) },
          refused,
        )
      if (as !== undefined) this.#known.set(as, reply)
    } else {
      const reply = await this.#acts(by, step.act, step.with, refused)
      if (step.as !== undefined) this.#known.set(step.as, reply)
    }
  }
  async does(): Promise<void> {
    for (const step of this.#task.does) await this.#carries(step)
  }
  async finds(): Promise<void> {
    const { boss } = this.#firm.people
    for (const [key, [type, title]] of Object.entries(this.#task.finds ?? {})) {
      const all = [
          ...(await itemsIn(boss, this.#id('shared'))),
          ...listIn(await boss.do('search', { query: title, type, limit: 50 }), 'results', Item),
        ],
        its = all.find((r) => r.title === title && r.type === type)
      if (its === undefined) throw new Error(`There is no ${type} with the title ${title}`)
      this.#knows(key, its.id, type)
    }
  }
  async states(): Promise<unknown> {
    const { boss } = this.#firm.people,
      all: Record<string, unknown> = {}
    for (const [key, type] of this.#types) {
      if (type === 'folder' || type === 'workspace')
        all[key] = (await itemsIn(boss, this.#id(key)))
          .map((i) => [i.type, i.title])
          .filter(([, title]) => key !== 'shared' || this.#isOurs(title ?? ''))
      else if (type !== 'upload' && !isRefusal(await boss.send('download', { id: this.#id(key), format: 'office' })))
        all[key] = await stateOf(boss, this.#id(key), type)
    }
    return all
  }
  #isOurs(title: string): boolean {
    return JSON.stringify(this.#task).includes(JSON.stringify(title))
  }
  async #drafts(key: string): Promise<typeof Draft.Type> {
    return Schema.decodeUnknownSync(Draft)(
      await this.#firm.real.place.database.ask(
        'select d.id, d.state from draft d join draft_file f on f.organisation_id = d.organisation_id and f.draft_id = d.id where f.artifact_id = $1 order by d.made_at',
        [this.#id(key)],
      ),
    )
  }
  async judges(): Promise<readonly string[]> {
    const all: string[] = []
    for (const truth of this.#task.holds) all.push(...(await this.#wrong(truth)))
    return all
  }
  async #wrong(truth: Truth): Promise<readonly string[]> {
    const { boss } = this.#firm.people
    const compares = (
      all: string,
      where: string,
      has: readonly string[] = [],
      hasNot: readonly string[] = [],
    ): readonly string[] => [
      ...has.filter((t) => !all.includes(t)).map((t) => `${where} does not say "${t}". It says: ${all.slice(0, 900)}`),
      ...hasNot.filter((t) => all.includes(t)).map((t) => `${where} says "${t}"`),
    ]
    if ('after' in truth) {
      await boss.edit(this.#id(truth.of), [
        ...Schema.decodeUnknownSync(Schema.Array(Schema.Record(Schema.String, Schema.Unknown)))(
          filled(truth.after, this.known),
        ),
      ])
      return []
    }
    if ('inside' in truth)
      return compares(
        (await itemsIn(boss, this.#id(truth.inside))).map((i) => `${i.title}\n`).join(''),
        truth.inside,
        truth.has?.map((t) => `${t}\n`),
        truth.hasNot?.map((t) => `${t}\n`),
      )
    if ('gone' in truth)
      return isRefusal(await this.#firm.people.mia.send('fetch', { id: this.#id(truth.gone) }))
        ? []
        : [`${truth.gone} is still there`]
    if ('person' in truth) return this.#mayDo(truth)
    if ('remarks' in truth) {
      const all = await remarksOf(boss, this.#id(truth.remarks)),
        said = (open: boolean): string =>
          all
            .filter((r) => r.open === open)
            .map((r) => r.text)
            .join('\n')
      return [
        ...compares(said(true), 'open remarks', truth.open, truth.done),
        ...compares(said(false), 'closed remarks', truth.done),
      ]
    }
    if ('links' in truth) {
      const links = (await sourcesOf(boss, this.#id(truth.links))).filter((s) =>
        ['current', 'changed', 'gone', 'not_visible_to_you', 'not_checked_yet'].includes(s.state ?? ''),
      )
      return [
        ...compares(
          links.map((s) => `[${s.value ?? ''}]`).join(' '),
          `the linked numbers of ${truth.links}`,
          truth.show.map((v) => `[${v}]`),
        ),
        ...links.filter((s) => s.state !== 'current').map((s) => `${s.place} is ${s.state ?? ''}`),
      ]
    }
    if ('sourced' in truth) {
      const all = await sourcesOf(boss, this.#id(truth.sourced))
      return truth.at
        .filter((at) => !all.some((s) => s.place.startsWith(at) && (s.state === 'cited' || s.state === 'current')))
        .map((at) => `${at} names no source: ${JSON.stringify(all).slice(0, 600)}`)
    }
    if ('saved' in truth)
      return compares(
        [...(await savedParts(boss, this.#id(truth.saved)))]
          .filter(([path]) => path.includes(truth.part))
          .map(([, text]) => text)
          .join('\n'),
        `${truth.part} of ${truth.saved}`,
        truth.has,
        truth.hasNot,
      )
    if ('drafts' in truth) {
      const are = (await this.#drafts(truth.drafts)).map((d) => d.state)
      return are.join() === truth.are.join()
        ? []
        : [`The drafts of ${truth.drafts} are ${are.join()}, not ${truth.are.join()}`]
    }
    if ('same' in truth) {
      const now = numberIn(await boss.do('fetch', { id: this.#id(truth.same) })),
        was = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Finite))(this.#known.get('before'))[
          truth.same
        ]
      return now === was ? [] : [`${truth.same} was changed`]
    }
    if ('handedOut' in truth)
      return Schema.decodeUnknownSync(Waiting)(
        await this.#firm.real.place.database.ask('select id from export where artifact_id = $1 and format = $2', [
          this.#id(truth.handedOut),
          truth.as,
        ]),
      ).length > 0
        ? []
        : [`Nobody got ${truth.handedOut} as ${truth.as}`]
    const draft = truth.inDraft === true ? (await this.#drafts(truth.of)).at(-1)?.id : undefined,
      { at = '' } = truth
    if (truth.inDraft === true && draft === undefined) return [`There is no draft of ${truth.of}`]
    const lines = (
      await linesOf(boss, this.#id(truth.of), this.#types.get(truth.of) ?? '', draft === undefined ? {} : { draft })
    ).filter((l) => l.place.startsWith(at))
    return compares(lines.map((l) => l.text).join('\n'), `${truth.of} ${at}`, truth.says, truth.neverSays)
  }
  async #mayDo({ person, may, of }: Extract<Truth, { readonly person: Who }>): Promise<readonly string[]> {
    const who = this.#firm.people[person],
      id = this.#id(of),
      reads = !isRefusal(await who.send('fetch', { id })),
      edits = reads && !isRefusal(await who.send('fetch', { id, what: 'history' })),
      can = edits ? 'edit' : reads ? 'read' : 'nothing'
    return can === may ? [] : [`${person} may ${can} with ${of}, not ${may}`]
  }
}
