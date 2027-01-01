import { readAs, isRefusal } from '@office/core'
import type { Office } from '@office/server'
import { Result, Schema } from 'effect'
import type { Turns } from '../long-runs/turns.ts'
import {
  everybodyIn,
  company,
  idIn,
  joins,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

interface Item {
  readonly name: string | undefined
  readonly parent: string | undefined
}
type Tree = ReadonlyMap<string, Item>
type Act =
  | { readonly kind: 'add'; readonly name: string; readonly parent: string | undefined }
  | { readonly kind: 'rename'; readonly id: string; readonly name: string }
  | { readonly kind: 'move'; readonly ids: readonly string[]; readonly parent: string | undefined }
  | { readonly kind: 'remove'; readonly id: string }
  | { readonly kind: 'undo'; readonly change: string; readonly did: string }
interface Done {
  readonly act: Act
  readonly change: string
  readonly revision: number
  readonly made: string | undefined
  readonly by: number
}
interface Past {
  readonly by: number
  readonly did: string
  readonly change: string
  readonly before: Tree
  readonly touched: readonly string[]
}
export interface FoldersRan {
  readonly wrong: string | undefined
  readonly counts: Readonly<Record<string, number>>
}
const Undone = Schema.Struct({ status: Schema.Literal('done'), change: Schema.String }),
  Replied = Schema.Struct({
    change: Schema.String,
    revision: Schema.Finite,
    made: Schema.optional(Schema.Array(Schema.Struct({ id: Schema.String }))),
  })
const people = ['ann', 'ben', 'cas', 'dan'] as const,
  names = ['Models', 'MODELS', 'Deals', 'Old', 'Plan', 'D\u00e9als', 'De\u0301als', 'Q1', 'Q2'] as const,
  mostFiles = 12,
  deepest = 10
const plain = (name: string): string => name.normalize('NFC').toLowerCase(),
  shown = (tree: Tree): string => JSON.stringify([...tree].sort(([a], [b]) => (a < b ? -1 : 1)))

function applied(tree: Tree, { act, made }: Done, past: readonly Past[]): Tree | string {
  const next = new Map(tree),
    missing = (id: string): string => `${id} was changed, and it was not there`
  switch (act.kind) {
    case 'add':
      return made === undefined
        ? 'A folder was made without an ID'
        : next.set(made, { name: act.name, parent: act.parent })
    case 'rename': {
      const its = next.get(act.id)
      return its === undefined ? missing(act.id) : next.set(act.id, { ...its, name: act.name })
    }
    case 'move':
      for (const id of act.ids) {
        const its = next.get(id)
        if (its === undefined) return missing(id)
        next.set(id, { ...its, parent: act.parent })
      }
      return next
    case 'remove':
      return next.delete(act.id) ? next : missing(act.id)
    case 'undo': {
      const its = past.find((p) => p.change === act.change)
      if (its === undefined) return 'Something was undone that nobody did'
      for (const id of its.touched) {
        const was = its.before.get(id)
        if (was === undefined) next.delete(id)
        else
          next.set(id, {
            name: its.did === 'move' ? (next.get(id)?.name ?? was.name) : was.name,
            parent: its.did === 'rename' ? next.get(id)?.parent : was.parent,
          })
      }
      return next
    }
  }
}
function brokenIn(tree: Tree, files: ReadonlySet<string>): string | undefined {
  const there = new Set<string>()
  for (const file of files) if (!tree.has(file)) return `The file ${file} is gone`
  for (const [id, { name, parent }] of tree) {
    const key = `${parent ?? 'top'}/${plain(name ?? '')}`
    if (name !== undefined && there.has(key)) return `Two folders are called ${name} in one place`
    if (name !== undefined) there.add(key)
    let at = parent,
      up = 0
    for (; at !== undefined && up <= deepest; up++) {
      const above = tree.get(at)
      if (above?.name === undefined) return `${id} is in ${at}, which is not there`
      at = above.parent
    }
    if (at !== undefined) return `${id} is inside itself, or too deep`
  }
  return undefined
}

export class FolderPeople {
  readonly #place: Place
  readonly #office: Office
  readonly #company: Company
  readonly #people: readonly Caller[]
  private constructor(place: Place, office: Office, acme: Company, all: readonly Caller[]) {
    this.#place = place
    this.#office = office
    this.#company = acme
    this.#people = all
  }
  static async start(): Promise<FolderPeople> {
    const place = await makePlace(),
      office = openOffice(place),
      acme = await company(office, 'acme'),
      all: Caller[] = [acme.boss]
    for (const name of people) all.push(await joins(office, acme, name))
    return new FolderPeople(place, office, acme, all)
  }
  async close(): Promise<void> {
    await this.#office.close()
    await this.#place.drop()
  }
  async #tree(workspace: string): Promise<Tree> {
    const rows = await this.#place.database.ask(
      'select id, name, parent_id as parent from folder where workspace_id = $1 and not gone union all select id, null, folder_id from artifact where workspace_id = $1 and not gone',
      [workspace],
    )
    return new Map(
      rows.map((row) => {
        const { id, name, parent } = Schema.decodeUnknownSync(
          Schema.Struct({
            id: Schema.String,
            name: Schema.NullOr(Schema.String),
            parent: Schema.NullOr(Schema.String),
          }),
        )(row)
        return [id, { name: name ?? undefined, parent: parent ?? undefined }]
      }),
    )
  }
  async #workspace(): Promise<{ readonly id: string; readonly files: ReadonlySet<string> }> {
    const { boss } = this.#company,
      made = await this.#office.settings.addWorkspace(boss.key, `W${Math.random()}`, 'UTC')
    if (isRefusal(made)) throw new Error(made.message)
    const shared = await boss.send('share', {
      id: made.id,
      change: { kind: 'give', to: everybodyIn(this.#company), role: 'editor' },
      changeId: boss.changeId(),
    })
    if (isRefusal(shared)) throw new Error(shared.message)
    if (shared['approvalUrl'] !== undefined) await boss.approve(shared)
    const files = new Set<string>()
    for (let n = 0; n < mostFiles; n++)
      files.add(idIn(await boss.do('create', { type: 'document', title: `n${n}`, in: made.id })))
    return { id: made.id, files }
  }
  async run(turns: Turns, length: number): Promise<FoldersRan> {
    const { id: workspace, files } = await this.#workspace(),
      counts: Record<string, number> = { done: 0, refused: 0, undone: 0, together: 0 },
      past: Past[] = [],
      back = new Set<string>(),
      roll = (most: number): number => Math.floor(turns.next() * most)
    let tree = await this.#tree(workspace)
    const of = <T>(all: readonly T[]): T | undefined => all[roll(all.length)],
      wrong = (why: string): FoldersRan => ({ wrong: why, counts })
    const choose = (by: number): Act => {
      const folders = [...tree].flatMap(([id, { name }]) => (name === undefined ? [] : [id])),
        parent = roll(4) === 0 ? undefined : of(folders),
        what = roll(20),
        one = of(folders),
        mine = past.filter((p) => p.by === by && !back.has(p.change)),
        last = of(mine.slice(-4))
      if (one === undefined || what < 4) return { kind: 'add', name: of(names) ?? 'Models', parent }
      if (what < 7) return { kind: 'rename', id: one, name: of(names) ?? 'Old' }
      if (what < 9) return { kind: 'remove', id: one }
      if (what < 13 && last !== undefined) return { kind: 'undo', change: last.change, did: last.did }
      return {
        kind: 'move',
        ids: [...new Set(Array.from({ length: 1 + roll(3) }, () => of(roll(2) === 0 ? folders : [...files]) ?? one))],
        parent,
      }
    }
    const does = async (by: number, act: Act): Promise<Done | string> => {
      const who = this.#people[by] ?? this.#company.boss,
        edit =
          act.kind === 'add'
            ? { edit: 'addFolder', name: act.name, ...(act.parent === undefined ? {} : { in: act.parent }) }
            : act.kind === 'rename'
              ? { edit: 'renameFolder', id: act.id, name: act.name }
              : act.kind === 'remove'
                ? { edit: 'removeEmptyFolder', id: act.id }
                : act.kind === 'move'
                  ? { edit: 'moveItems', ids: act.ids, ...(act.parent === undefined ? {} : { in: act.parent }) }
                  : undefined
      const reply =
        act.kind === 'undo'
          ? await who.send('undo', { of: [act.change], changeId: who.changeId() })
          : await who.tryEdit(workspace, [edit ?? {}])
      if (isRefusal(reply)) return `${reply.refused}: ${reply.message}`
      const undone = readAs(Undone, reply),
        [row] =
          act.kind === 'undo' && Result.isSuccess(undone)
            ? await this.#place.database.ask('select revision from folder_change where id = $1', [
                undone.success.change,
              ])
            : [],
        read = readAs(Replied, row === undefined ? reply : { ...reply, revision: Number(row['revision']) })
      return Result.isSuccess(read)
        ? { act, by, change: read.success.change, revision: read.success.revision, made: read.success.made?.[0]?.id }
        : `asks: ${JSON.stringify(reply).slice(0, 200)}`
    }
    for (const _ of turns.steps(length)) {
      const acts = Array.from({ length: 1 + roll(4) }, () => {
          const by = roll(this.#people.length)
          return { by, act: choose(by) }
        }),
        replies = await Promise.all(acts.map(({ by, act }) => does(by, act)))
      turns.say(
        acts
          .map(({ by, act }, i) => {
            const reply = replies[i]
            return `${by} ${JSON.stringify(act)} -> ${typeof reply === 'string' ? reply : `done at ${reply?.revision ?? 0}${reply?.made === undefined ? '' : `, ${reply.made}`}`}`
          })
          .join('\n  '),
      )
      const done = replies.flatMap((r) => (typeof r === 'string' ? [] : [r])).sort((a, b) => a.revision - b.revision),
        [odd] = replies.flatMap((r) => (typeof r === 'string' && r.startsWith('asks:') ? [r] : []))
      if (odd !== undefined) return wrong(`Nobody asked for an answer like this: ${odd}`)
      if (new Set(done.map((d) => d.revision)).size !== done.length) return wrong('Two changes have one number')
      counts['refused'] = (counts['refused'] ?? 0) + replies.length - done.length
      counts['together'] = (counts['together'] ?? 0) + (done.length > 1 ? 1 : 0)
      for (const one of done) {
        const next = applied(tree, one, past)
        if (typeof next === 'string') return wrong(next)
        const { act } = one,
          touched =
            act.kind === 'move'
              ? act.ids
              : act.kind === 'add'
                ? [one.made ?? '']
                : act.kind === 'undo'
                  ? (past.find((p) => p.change === act.change)?.touched ?? [])
                  : [act.id]
        if (act.kind === 'undo') {
          back.add(act.change)
          counts['undone'] = (counts['undone'] ?? 0) + 1
        }
        past.push({
          by: one.by,
          did: act.kind === 'undo' ? act.did : act.kind,
          change: one.change,
          before: tree,
          touched,
        })
        counts['done'] = (counts['done'] ?? 0) + 1
        tree = next
      }
      const now = await this.#tree(workspace),
        broken = brokenIn(now, files)
      if (broken !== undefined) return wrong(broken)
      if (shown(now) !== shown(tree))
        return wrong(
          `The folders are not what the accepted changes say:\n  expected ${shown(tree)}\n  became   ${shown(now)}`,
        )
    }
    return { wrong: undefined, counts }
  }
}
