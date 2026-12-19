import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { besideOthers } from './every-edit-among-people.data.ts'
import { openFiles, type Files } from './changed-in-office.ts'
import { everyEditOf, look, spoiled, takesBack, withoutItsTarget, type Answer, type EveryEdit } from './every-edit-among-people.ts'
import { goesLive } from './live-person.ts'
import { agentOf, joins, type Caller } from './test-office.ts'
import { Typist } from './typist.ts'

const types = { spreadsheet: sheet, deck, document: doc } as const
const Example = z.looseObject({ edit: z.string() })
type Refused = Extract<Answer, { readonly is: 'refused' }>
const isNamed = (message: string): boolean => message.startsWith('It is called') || (message.includes('mia') && !/\b[a-z]_\d/.test(message) && !message.includes('this place'))
const isFair = (name: string, { why, message }: Refused, reason: 'changed_since' | 'locked'): boolean => why === 'deleted' || (why === 'not_yours' && name === 'editComment') || (why === reason && isNamed(message))
describe('every edit, with other people in the file', () => {
  let files: Files, boss: Caller, mia: Caller, vic: Caller, cole: Caller
  beforeAll(async () => {
    files = await openFiles()
    ;({ boss, mia } = files)
    vic = await joins(files.office, files.acme, 'vic', 'viewer')
    cole = await joins(files.office, files.acme, 'cole', 'commenter')
  }, 120_000)
  afterAll(() => files.close())

  const typing = async (id: string): Promise<Typist> => Typist.in(goesLive(files.office, mia, id), goesLive(files.office, boss, id))
  describe.each(['spreadsheet', 'deck', 'document'] as const)('in a %s', (kind) => {
    let every: EveryEdit
    const roles = new Map<string, string>(types[kind].edits.map((e) => [e.name, e.role]))
    beforeAll(async () => { every = await everyEditOf(files, kind, cole) }, 120_000)
    it('A05 A06 A07 A09 is tried here, also a new one', () => { expect(every.missing).toEqual([]) })
    it('A05 is refused when somebody else changed, deleted or is typing in what it changes', async () => {
      const wrong: string[] = [], found = { fitsBeside: new Set<string>(), fitsBesideTyping: new Set<string>(), fitsWhereItsPlaceWas: new Set<string>(), hasNothingToTypeIn: new Set<string>(), hasNoTarget: new Set<string>() }
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), { edit: name } = edit, typist = await typing(id), before = await look(boss, id), first = await every.ask(mia, id, await look(mia, id), edit)
        const undoes = async (who: Caller, changes: readonly string[]): Promise<void> => { const left = await takesBack(who, changes); if (left !== undefined) wrong.push(`${name} cannot be taken back: ${left}`) }
        if (first.is === 'refused' || (name !== 'rename' && first.revision === before.baseRevision)) { wrong.push(`${name} by the first person: ${first.says}`); typist.leave(); await undoes(boss, done); continue }
        const places = first.revision === before.baseRevision ? [] : await typist.placesOf(first.change), second = await every.ask(boss, id, before, edit)
        if (second.is === 'done') found.fitsBeside.add(name)
        else if (!isFair(name, second, 'changed_since')) wrong.push(`${name} after the same edit of somebody else: ${second.says}`)
        await undoes(boss, [...(second.is === 'done' ? [second.change] : []), first.change])
        if (places.length === 0) found.hasNothingToTypeIn.add(name)
        for (const place of places) {
          const letsGo = await typist.holds(place), reply = await every.ask(boss, id, await look(boss, id), edit)
          if (reply.is === 'done') { found.fitsBesideTyping.add(name); await undoes(boss, [reply.change]) }
          else if (!isFair(name, reply, 'locked')) wrong.push(`${name} while somebody types in ${place}: ${reply.says}`)
          await letsGo()
        }
        typist.leave()
        const deletes = withoutItsTarget(kind, edit)
        if (deletes === undefined) found.hasNoTarget.add(name)
        else {
          const old = await look(boss, id), deleted = await every.ask(mia, id, await look(mia, id), deletes)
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
      expect({ wrong, ...found }).toEqual({ wrong: [], ...besideOthers[kind] })
    }, 900_000)
    it('A06 is refused for a person without the role it needs, and changes nothing', async () => {
      const wrong: string[] = [], reads = await agentOf(mia, true)
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), basis = await look(vic, id), comments = roles.get(edit.edit) === 'commenter'
        for (const who of [vic, reads]) { const reply = await every.ask(who, id, await look(who, id), edit); if (reply.is === 'done' || reply.why !== 'not_allowed') wrong.push(`${edit.edit} by a ${who === vic ? 'viewer' : 'reading agent'}: ${reply.says}`) }
        const reply = await every.ask(cole, id, await look(cole, id), edit)
        if (comments ? reply.is === 'refused' && reply.why !== 'not_yours' : reply.is === 'done' || reply.why !== 'not_allowed' || !reply.message.includes('editor')) wrong.push(`${edit.edit} by a commenter: ${reply.says}`)
        if (reply.is === 'done') { const left = await takesBack(cole, [reply.change]); if (left !== undefined) wrong.push(`${edit.edit} by a commenter stays: ${left}`) } else if ((await look(vic, id)).baseRevision !== basis.baseRevision) wrong.push(`${edit.edit} changed something`)
        const left = await takesBack(boss, done)
        if (left !== undefined) wrong.push(`What was made for ${edit.edit} stays: ${left}`)
      }
      expect(wrong).toEqual([])
    }, 600_000)
    it('A07 is done once when the same call comes twice, and refused when the ID was used for something else', async () => {
      const wrong: string[] = []
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), basis = await look(mia, id), changeId = mia.changeId(), first = await every.ask(mia, id, basis, edit, changeId)
        if (first.is === 'refused') { wrong.push(`${edit.edit}: ${first.says}`); await takesBack(boss, done); continue }
        const again = await every.ask(mia, id, basis, edit, changeId), other = await every.ask(mia, id, basis, { ...edit, edit: 'rename', title: 'Other content' }, changeId), now = await look(mia, id)
        if (again.is === 'refused' || again.change !== first.change) wrong.push(`${edit.edit} sent twice: ${again.says}`)
        if (other.is === 'done' || other.why !== 'invalid') wrong.push(`${edit.edit}, the ID used for something else: ${other.says}`)
        if (now.baseRevision !== first.revision || now.baseRevision > basis.baseRevision + 1) wrong.push(`${edit.edit} was saved ${now.baseRevision - basis.baseRevision} times`)
        const left = await takesBack(boss, [first.change, ...done])
        if (left !== undefined) wrong.push(`${edit.edit} cannot be taken back: ${left}`)
      }
      expect(wrong).toEqual([])
    }, 600_000)
    it('A09 is refused when something is missing or wrong in it, with the field and a right example', async () => {
      const wrong: string[] = []
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), right = types[kind].edits.find((e) => e.name === edit.edit), basis = await look(mia, id)
        if (right === undefined) throw new Error(`There is no edit ${edit.edit}`)
        for (const [field, bad] of spoiled(edit, right.input)) {
          const reply = await every.ask(mia, id, basis, bad), example = reply.is === 'refused' ? /The right form is like (\{.*\})$/s.exec(reply.message)?.[1] : undefined, { edit: named, ...said } = example === undefined ? { edit: 'no example' } : Example.parse(JSON.parse(example))
          if (reply.is === 'done' || reply.why !== 'invalid' || !reply.message.includes(field) || named !== edit.edit || !right.input.safeParse(said).success) wrong.push(`${edit.edit}, ${field} in ${JSON.stringify(bad).slice(0, 200)}: ${reply.says}`)
        }
        if ((await look(mia, id)).baseRevision !== basis.baseRevision) wrong.push(`${edit.edit} changed something`)
        await takesBack(boss, done)
      }
      expect(wrong).toEqual([])
    }, 900_000)
  })
})
