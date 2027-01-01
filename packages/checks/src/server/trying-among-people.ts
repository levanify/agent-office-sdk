import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'
import { openFiles, type Files } from './changed-in-office.ts'
import {
  look,
  spoiled,
  takesBack,
  withoutItsTarget,
  type Answer,
  type EveryEdit,
  type Look,
} from './every-edit-among-people.ts'
import { goesLive } from './live-person.ts'
import { agentOf, joins, type Caller } from './test-office.ts'
import { Typist } from './typist.ts'

const types = { spreadsheet: sheet, deck, document: doc } as const
const Example = giving({ edit: Schema.String })
type Refused = Extract<Answer, { readonly is: 'refused' }>
const isNamed = (message: string, who: 'mia' | 'ola'): boolean =>
  message.startsWith('It is called') ||
  (message.includes(who) &&
    !/\b[a-z]{1,2}_\w/.test(message.replaceAll(/ \(a_\w+\)/g, '')) &&
    !message.includes('this place'))
const inTheWay = new Map([
  ['setTable', 'name_taken'],
  ['addSheet', 'name_taken'],
  ['copySheet', 'name_taken'],
  ['setSensitivityTable', 'would_cover'],
  ['linkTo', 'linked'],
  ['editComment', 'not_yours'],
  ['setCellWatch', 'nothing_to_change'],
])
const isFair = (
  name: string,
  { why, message }: Refused,
  reason: 'changed_since' | 'locked',
  who: 'mia' | 'ola' = 'mia',
): boolean => why === 'deleted' || why === inTheWay.get(name) || (why === reason && isNamed(message, who))
const rolesIn = (every: EveryEdit): ReadonlyMap<string, string> =>
  new Map<string, string>(types[every.kind].edits.map((e) => [e.name, e.role]))

export interface People {
  readonly files: Files
  readonly boss: Caller
  readonly mia: Caller
  readonly ola: Caller
  readonly vic: Caller
  readonly cole: Caller
}
export interface Beside {
  readonly fitsBeside: ReadonlySet<string>
  readonly fitsBesideTyping: ReadonlySet<string>
  readonly fitsWhereItsPlaceWas: ReadonlySet<string>
  readonly hasNothingToTypeIn: ReadonlySet<string>
  readonly hasNoTarget: ReadonlySet<string>
}
export async function openPeople(): Promise<People> {
  const files = await openFiles(),
    { boss, mia, office, acme } = files
  return {
    files,
    boss,
    mia,
    ola: await joins(office, acme, 'ola', 'owner'),
    vic: await joins(office, acme, 'vic', 'viewer'),
    cole: await joins(office, acme, 'cole', 'commenter'),
  }
}
export async function besideOthers(
  { boss, mia, ola, files }: People,
  every: EveryEdit,
): Promise<Beside & { readonly wrong: readonly string[] }> {
  const wrong: string[] = [],
    roles = rolesIn(every),
    found = {
      fitsBeside: new Set<string>(),
      fitsBesideTyping: new Set<string>(),
      fitsWhereItsPlaceWas: new Set<string>(),
      hasNothingToTypeIn: new Set<string>(),
      hasNoTarget: new Set<string>(),
    }
  for (const trial of every.trials) {
    const { id, edit, done } = await every.ready(trial),
      { edit: name } = edit,
      typist = await Typist.in(goesLive(files.office, mia, id), goesLive(files.office, boss, id)),
      before = await look(boss, id),
      [actor, called] = roles.get(name) === 'owner' ? ([ola, 'ola'] as const) : ([mia, 'mia'] as const),
      first = await every.ask(actor, id, await look(actor, id), edit)
    const undoes = async (who: Caller, changes: readonly string[]): Promise<void> => {
      const left = await takesBack(who, changes)
      if (left !== undefined) wrong.push(`${name} cannot be taken back: ${left}`)
    }
    if (first.is === 'refused' || (name !== 'rename' && first.revision === before.baseRevision)) {
      wrong.push(`${name} by the first person: ${first.says}`)
      typist.leave()
      await undoes(boss, done)
      continue
    }
    const places = first.revision === before.baseRevision ? [] : await typist.placesOf(first.change),
      second = await every.ask(boss, id, before, edit)
    if (second.is === 'done') found.fitsBeside.add(name)
    else if (!isFair(name, second, 'changed_since', called))
      wrong.push(`${name} after the same edit of somebody else: ${second.says}`)
    await undoes(boss, [...(second.is === 'done' ? [second.change] : []), first.change])
    if (places.length === 0) found.hasNothingToTypeIn.add(name)
    for (const place of places) {
      const letsGo = await typist.holds(place),
        reply = await every.ask(boss, id, await look(boss, id), edit)
      if (name === 'setSubjectIndex' && !place.startsWith('made/') && (reply.is === 'done' || reply.why !== 'locked'))
        wrong.push('A subject mark must wait until its paragraph is released')
      if (reply.is === 'done' && name === 'setBibliographySource' && !place.startsWith('made/'))
        wrong.push('A citation changed a paragraph held by another author')
      if (reply.is === 'done') {
        found.fitsBesideTyping.add(name)
        await undoes(boss, [reply.change])
      } else if (!isFair(name, reply, 'locked')) wrong.push(`${name} while somebody types in ${place}: ${reply.says}`)
      await letsGo()
    }
    typist.leave()
    const deletes = withoutItsTarget(every.kind, edit)
    if (deletes === undefined) found.hasNoTarget.add(name)
    else {
      const old = await look(boss, id),
        deleted = await every.ask(mia, id, await look(mia, id), deletes)
      if (deleted.is === 'refused') found.hasNoTarget.add(name)
      else {
        const reply = await every.ask(boss, id, old, edit)
        if (reply.is === 'done') found.fitsWhereItsPlaceWas.add(name)
        else if (!isFair(name, reply, 'changed_since')) wrong.push(`${name} after its place was deleted: ${reply.says}`)
        await undoes(boss, [...(reply.is === 'done' ? [reply.change] : []), deleted.change])
      }
    }
    await undoes(boss, done)
  }
  return { wrong, ...found }
}
export async function withoutItsRole({ boss, mia, vic, cole }: People, every: EveryEdit): Promise<readonly string[]> {
  const wrong: string[] = [],
    roles = rolesIn(every),
    reads = await agentOf(mia, true),
    looks = new Map<string, Look>()
  const looked = async (who: Caller, id: string): Promise<Look> => {
    const key = `${who.key} ${id}`,
      its = looks.get(key) ?? (await look(who, id))
    looks.set(key, its)
    return its
  }
  for (const trial of every.trials) {
    const { id, edit, done } = await every.ready(trial),
      basis = await look(vic, id),
      role = roles.get(edit.edit) ?? 'editor',
      comments = role === 'commenter'
    for (const who of [vic, reads]) {
      const reply = await every.ask(who, id, await looked(who, id), edit)
      if (reply.is === 'done' || reply.why !== 'not_allowed')
        wrong.push(`${edit.edit} by a ${who === vic ? 'viewer' : 'reading agent'}: ${reply.says}`)
    }
    if (role === 'owner') {
      const reply = await every.ask(mia, id, await look(mia, id), edit)
      if (reply.is === 'done' || reply.why !== 'not_allowed' || !reply.message.includes(role))
        wrong.push(`${edit.edit} by an editor: ${reply.says}`)
    }
    const reply = await every.ask(cole, id, await look(cole, id), edit)
    if (
      comments
        ? reply.is === 'refused' && reply.why !== 'not_yours'
        : reply.is === 'done' || reply.why !== 'not_allowed' || !reply.message.includes(role)
    )
      wrong.push(`${edit.edit} by a commenter: ${reply.says}`)
    if (reply.is === 'done') {
      const left = await takesBack(cole, [reply.change])
      if (left !== undefined) wrong.push(`${edit.edit} by a commenter stays: ${left}`)
    } else if ((await look(vic, id)).baseRevision !== basis.baseRevision) wrong.push(`${edit.edit} changed something`)
    const left = await takesBack(boss, done)
    if (left !== undefined) wrong.push(`What was made for ${edit.edit} stays: ${left}`)
  }
  return wrong
}
export async function sentTwice({ boss, mia, ola }: People, every: EveryEdit): Promise<readonly string[]> {
  const wrong: string[] = [],
    roles = rolesIn(every)
  for (const trial of every.trials) {
    const { id, edit, done } = await every.ready(trial),
      who = roles.get(edit.edit) === 'owner' ? ola : mia,
      basis = await look(who, id),
      changeId = who.changeId(),
      first = await every.ask(who, id, basis, edit, changeId)
    if (first.is === 'refused') {
      wrong.push(`${edit.edit}: ${first.says}`)
      await takesBack(boss, done)
      continue
    }
    const again = await every.ask(who, id, basis, edit, changeId),
      other = await every.ask(who, id, basis, { ...edit, edit: 'rename', title: 'Other content' }, changeId),
      now = await look(mia, id)
    if (again.is === 'refused' || again.change !== first.change) wrong.push(`${edit.edit} sent twice: ${again.says}`)
    if (other.is === 'done' || other.why !== 'invalid')
      wrong.push(`${edit.edit}, the ID used for something else: ${other.says}`)
    if (now.baseRevision !== first.revision || now.baseRevision > basis.baseRevision + 1)
      wrong.push(`${edit.edit} was saved ${now.baseRevision - basis.baseRevision} times`)
    const left = await takesBack(boss, [first.change, ...done])
    if (left !== undefined) wrong.push(`${edit.edit} cannot be taken back: ${left}`)
  }
  return wrong
}
export async function withWrongInput({ boss, mia, ola }: People, every: EveryEdit): Promise<readonly string[]> {
  const wrong: string[] = []
  for (const trial of every.trials) {
    const { id, edit, done } = await every.ready(trial),
      right = types[every.kind].edits.find((e) => e.name === edit.edit),
      who = right?.role === 'owner' ? ola : mia,
      basis = await look(who, id)
    if (right === undefined) throw new Error(`There is no edit ${edit.edit}`)
    for (const [field, bad] of spoiled(edit, right.input)) {
      const reply = await every.ask(who, id, basis, bad),
        example = reply.is === 'refused' ? /The right form is like (\{.*\})$/s.exec(reply.message)?.[1] : undefined,
        { edit: named, ...said } =
          example === undefined ? { edit: 'no example' } : Schema.decodeUnknownSync(Example)(JSON.parse(example))
      if (
        reply.is === 'done' ||
        reply.why !== 'invalid' ||
        !reply.message.includes(field) ||
        named !== edit.edit ||
        Result.isFailure(readAs(right.input, said))
      )
        wrong.push(`${edit.edit}, ${field} in ${JSON.stringify(bad).slice(0, 200)}: ${reply.says}`)
    }
    if ((await look(mia, id)).baseRevision !== basis.baseRevision) wrong.push(`${edit.edit} changed something`)
    await takesBack(boss, done)
  }
  return wrong
}
