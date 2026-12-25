import { actions, isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { needs, notThere, onlyPeopleShare, rankOf, roleFrom } from '../access/roles.ts'
import { restOf } from '../access/still-stands.ts'
import type { Crossing } from '../artifacts/crossing.ts'
import type { About, Opened, Work } from '../artifacts/keeper.ts'
import { accessChange } from '../store/access-change.ts'
import { artifact } from '../store/artifact.ts'
import { grant, type GrantRow } from '../store/grant.ts'
import { link } from '../store/link.ts'
import { workspace } from '../store/workspace.ts'
import { sharing, type Reader } from '../store/together/sharing.ts'
import { freshId } from '../store/together/transaction.ts'
import { newReadersSee } from './confirm.ts'
import { answered, carry, type Answer, type Call, type Carried } from './handler.ts'
import { tooLargeForNewReaders } from './too-large.ts'

type Moving =
  | { readonly kind: 'give'; readonly to: string; readonly role: Role }
  | { readonly kind: 'remove'; readonly from: string }
  | { readonly kind: 'restrict'; readonly on: boolean }
  | { readonly kind: 'move'; readonly to: string }
interface Input {
  readonly id: string
  readonly change: Moving
  readonly changeId: string
}
interface Told {
  readonly says: string
  readonly items: readonly (Pick<Crossing, 'name' | 'detail'> & Partial<Crossing>)[]
}

const owners = (all: readonly GrantRow[], without: string): boolean =>
  all.some((g) => g.role === 4 && g.principal !== without)
async function stays(work: Work, input: Input, without: string): Promise<Refusal | undefined> {
  const own = await work.tx.all(grant.on, { about: input.id }),
    its = input.id.startsWith('a_') ? await work.tx.one(artifact.one, { id: input.id }) : undefined
  const above = its === undefined || its.restricted ? [] : await work.tx.all(grant.on, { about: its.workspace_id })
  return owners([...own, ...above], without)
    ? undefined
    : refuse('invalid', 'This is the last owner. Make somebody else an owner first')
}
async function sharedFile(work: Work, id: string): Promise<Opened | About | Refusal> {
  const opened = work.file(id, 'main', 'save')
  if (!isRefusal(opened) || opened.refused !== 'too_large') return opened
  const about = await work.about(id)
  if (isRefusal(about)) return about
  const isAsItArrived =
    about.row.revision === 0 &&
    about.row.first_from === null &&
    (await work.tx.all(link.into, { artifact: id })).length === 0
  return isAsItArrived ? about : opened
}
async function carryOut(
  work: Work,
  input: Input,
  opened: About | undefined,
): Promise<string | Refusal> {
  const { change, id } = input,
    about = { workspace: id.startsWith('w_') ? id : null, artifact: id.startsWith('a_') ? id : null }
  if (change.kind === 'give') {
    const { to, role } = change,
      its = await work.tx.one(grant.called, { principal: to })
    if (its === undefined) return refuse('not_found', 'Nobody in this organisation has this ID')
    const no = role === 'owner' ? undefined : await stays(work, input, to)
    if (no !== undefined) return no
    await work.tx.tell(grant.put, { id: freshId('g'), ...about, principal: to, role: rankOf(role) })
    return `Make ${its.name} ${role}`
  }
  if (change.kind === 'remove') {
    const { from } = change,
      its = await work.tx.one(grant.called, { principal: from }),
      no = await stays(work, input, from)
    if (no !== undefined) return no
    const taken = await work.tx.tell(grant.remove, { about: id, whose: from })
    const made =
      about.workspace === null ? 0 : await work.tx.tell(sharing.dropMade, { workspace: id, principal: from })
    if (its === undefined || taken + made === 0)
      return refuse(
        'invalid',
        'They have no access of their own here. It comes from the workspace, from a group, or from the whole organisation',
      )
    return `Take access away from ${its.name}`
  }
  if (opened === undefined) return refuse('invalid', 'A workspace cannot be restricted or moved')
  if (change.kind === 'restrict') {
    if (change.on)
      await work.tx.tell(grant.put, { id: freshId('g'), ...about, principal: work.asking.who?.own ?? '', role: 4 })
    await work.tx.tell(artifact.restrict, { id, on: change.on })
    return change.on
      ? 'Let only the people open it who are named on the file'
      : 'Let everyone open it who can open the workspace'
  }
  const to = await work.tx.one(workspace.one, { id: change.to }),
    no = needs(roleFrom(to?.role), 'editor')
  if (to === undefined || no !== undefined) return no ?? notThere()
  if (to.id === opened.row.workspace_id) return refuse('invalid', 'The file is in this workspace already')
  await work.tx.tell(workspace.hold, { ids: [to.id, opened.row.workspace_id] })
  await work.tx.tell(artifact.toWorkspace, { id, workspace: to.id })
  return `Move it to the workspace "${to.name}"`
}
const changed = (
  before: readonly Reader[],
  after: readonly Reader[],
): readonly Pick<Crossing, 'name' | 'detail'>[] => {
  const was = new Map(before.map((r) => [r.id, r.role])),
    now = new Map(after.map((r) => [r.id, r.role]))
  const gets = after
    .filter((r) => was.get(r.id) !== r.role)
    .map((r) => ({
      name: r.name,
      detail: was.has(r.id)
        ? `will be ${String(roleFrom(r.role))} instead of ${String(roleFrom(was.get(r.id)))}`
        : `will be ${String(roleFrom(r.role))}. They cannot open it today`,
    }))
  return [
    ...gets,
    ...before
      .filter((r) => !now.has(r.id))
      .map((r) => ({ name: r.name, detail: 'will not be able to open it any more' })),
  ]
}
export const share = (): Carried =>
  carry(actions.share, {
    wants: (input: Input) =>
      input.id.startsWith('a_') ? [{ artifact: input.id, branch: 'main', how: 'save' as const }] : [],
    before: async ({ meet }, key, { change }) => {
      const met = change.kind === 'give' ? await meet(key, change.to) : true
      return isRefusal(met) ? met : undefined
    },
    run: async (work: Work, call: Call, input: Input) => {
      if (call.via === 'agent' && ['give', 'remove'].includes(input.change.kind)) return onlyPeopleShare()
      const opened = input.id.startsWith('a_') ? await sharedFile(work, input.id) : undefined
      if (isRefusal(opened)) return opened
      const space = opened === undefined ? await work.tx.one(workspace.one, { id: input.id }) : undefined
      if (opened === undefined && space === undefined) return notThere()
      const no = needs(opened === undefined ? roleFrom(space?.role) : opened.role, 'owner')
      if (no !== undefined) return no
      if (space?.mine === true)
        return refuse(
          'invalid',
          '"My files" belongs to one person. Share a single file, or move it to another workspace',
        )
      if (space !== undefined) await work.tx.tell(workspace.hold, { ids: [space.id] })
      const shown = await changing(work, input, opened)
      if (isRefusal(shown)) return shown
      call.confirmations.ask({
        says: `${shown.says}: "${opened?.row.title ?? space?.name ?? ''}"`,
        items: shown.items,
        belongsTo: input.id,
        rests: [opened === undefined ? { id: input.id, role: 'editor' } : restOf(opened)],
      })
      const id = freshId('k')
      await work.tx.tell(accessChange.add, {
        id,
        about: input.id,
        approval: call.approved?.id ?? null,
        what: JSON.stringify({ ...input.change, people: shown.items.map(({ name, detail }) => ({ name, detail })) }),
      })
      work.later(() => {
        call.desk.accessChanged(call.who.organisation_id)
      })
      return finished(id)
    },
  })
async function changing(
  work: Work,
  input: Input,
  opened: Opened | About | undefined,
): Promise<Told | Refusal> {
  const readers = () =>
    opened === undefined
      ? work.tx.all(sharing.workspaceReaders, { workspace: input.id })
      : work.tx.all(sharing.readers, { artifact: input.id })
  const before = await readers(),
    says = await carryOut(work, input, opened)
  if (isRefusal(says)) return says
  const after = await readers(),
    had = new Map(before.map((r) => [r.id, r.role])),
    more = new Set(after.filter((r) => r.role > (had.get(r.id) ?? 0)).map((r) => r.id))
  const seen =
    more.size === 0
      ? []
      : opened === undefined
        ? await crossingIn(work, input.id, more)
        : 'held' in opened
          ? await newReadersSee(work, opened, more)
          : []
  return isRefusal(seen) ? seen : { says, items: [...changed(before, after), ...seen] }
}
async function crossingIn(work: Work, id: string, people: ReadonlySet<string>): Promise<readonly Crossing[] | Refusal> {
  const all: Crossing[] = [],
    files = await work.tx.all(sharing.inWorkspace, { workspace: id })
  work.needed(files.map((file) => ({ artifact: file.id, branch: 'main', how: 'source' })))
  for (const file of files) {
    const opened = work.file(file.id, 'main', 'source')
    const found = isRefusal(opened) ? opened : await newReadersSee(work, opened, people)
    if (isRefusal(found)) return found.refused === 'too_large' ? tooLargeForNewReaders(file.title) : found
    all.push(...found.map((f) => ({ ...f, name: `${file.title}, ${f.name}`, files: [...f.files, file.id] })))
  }
  return all
}
const finished = (change: string): Answer => answered({ status: 'done', change }, [])
