import { isRefusal } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { besideOthers } from './every-edit-among-people.data.ts'
import { openFiles, type Files } from './changed-in-office.ts'
import { answered, everyEditOf, isDone, look, spoiled, takesBack, withoutItsTarget, type EveryEdit } from './every-edit-among-people.ts'
import { goesLive } from './live-person.ts'
import { agentOf, idIn, joins, numberIn, type Caller } from './test-office.ts'
import { Typist } from './typist.ts'

const types = { spreadsheet: sheet, deck, document: doc } as const
const Example = z.looseObject({ edit: z.string() })
const isNamed = (message: string): boolean => message.includes('mia') && !/\b[a-z]_\d/.test(message) && !message.includes('this place')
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
    beforeAll(async () => { every = await everyEditOf(files, kind) }, 120_000)
    it('A05 A06 A07 A09 is tried here, also a new one', () => { expect(every.missing).toEqual([]) })
    it('A05 is refused when somebody else changed, deleted or is typing in what it changes', async () => {
      const wrong: string[] = [], found = { fitsBeside: new Set<string>(), fitsBesideTyping: new Set<string>(), hasNothingToTypeIn: new Set<string>(), hasNoTarget: new Set<string>() }
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), { edit: name } = edit, typist = await typing(id), before = await look(boss, id), first = await every.ask(mia, id, await look(mia, id), edit)
        if (!isDone(first)) { wrong.push(`${name} by the first person: ${answered(first)}`); typist.leave(); await takesBack(boss, done); continue }
        const places = numberIn(first) === before.baseRevision ? [] : await typist.placesOf(idIn(first, 'change')), second = await every.ask(boss, id, before, edit)
        if (isDone(second)) found.fitsBeside.add(name)
        else if (!isRefusal(second) || second.refused !== 'changed_since' || !isNamed(second.message)) wrong.push(`${name} after the same edit of somebody else: ${answered(second)}`)
        await takesBack(boss, [...(isDone(second) ? [idIn(second, 'change')] : []), idIn(first, 'change')])
        if (places.length === 0) found.hasNothingToTypeIn.add(name)
        for (const place of places) {
          const letsGo = await typist.holds(place), reply = await every.ask(boss, id, await look(boss, id), edit)
          if (isDone(reply)) { found.fitsBesideTyping.add(name); await takesBack(boss, [idIn(reply, 'change')]) }
          else if (!isRefusal(reply) || reply.refused !== 'locked' || !isNamed(reply.message)) wrong.push(`${name} while somebody types in ${place}: ${answered(reply)}`)
          await letsGo()
        }
        typist.leave()
        const deletes = withoutItsTarget(kind, edit)
        if (deletes === undefined) found.hasNoTarget.add(name)
        else {
          const old = await look(boss, id), deleted = await every.ask(mia, id, await look(mia, id), deletes)
          if (!isDone(deleted)) wrong.push(`${name}, the place it changes cannot be deleted: ${answered(deleted)}`)
          else {
            const reply = await every.ask(boss, id, old, edit)
            if (!isRefusal(reply) || !['changed_since', 'deleted'].includes(reply.refused)) wrong.push(`${name} after its place was deleted: ${answered(reply)}`)
            await takesBack(boss, [...(isDone(reply) ? [idIn(reply, 'change')] : []), idIn(deleted, 'change')])
          }
        }
        await takesBack(boss, done)
      }
      expect({ wrong, ...found }).toEqual({ wrong: [], ...besideOthers[kind] })
    }, 900_000)
    it('A06 is refused for a person without the role it needs, and changes nothing', async () => {
      const wrong: string[] = [], reads = await agentOf(mia, true)
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), basis = await look(vic, id), comments = roles.get(edit.edit) === 'commenter'
        for (const who of [vic, reads]) { const reply = await every.ask(who, id, await look(who, id), edit); if (!isRefusal(reply) || reply.refused !== 'not_allowed') wrong.push(`${edit.edit} by a ${who === vic ? 'viewer' : 'reading agent'}: ${answered(reply)}`) }
        const reply = await every.ask(cole, id, await look(cole, id), edit)
        if (comments ? !isDone(reply) && !(isRefusal(reply) && reply.refused === 'not_allowed' && /wrote|else/.test(reply.message)) : !isRefusal(reply) || reply.refused !== 'not_allowed' || !reply.message.includes('editor')) wrong.push(`${edit.edit} by a commenter: ${answered(reply)}`)
        if (isDone(reply)) { const left = await takesBack(cole, [idIn(reply, 'change')]); if (left !== undefined) wrong.push(`${edit.edit} by a commenter stays: ${left}`) } else if ((await look(vic, id)).baseRevision !== basis.baseRevision) wrong.push(`${edit.edit} changed something`)
        const left = await takesBack(boss, done)
        if (left !== undefined) wrong.push(`What was made for ${edit.edit} stays: ${left}`)
      }
      expect(wrong).toEqual([])
    }, 600_000)
    it('A07 is done once when the same call comes twice, and refused when the ID was used for something else', async () => {
      const wrong: string[] = []
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), basis = await look(mia, id), changeId = mia.changeId(), first = await every.ask(mia, id, basis, edit, changeId)
        if (!isDone(first)) { wrong.push(`${edit.edit}: ${answered(first)}`); await takesBack(boss, done); continue }
        const again = await every.ask(mia, id, basis, edit, changeId), other = await every.ask(mia, id, basis, { ...edit, edit: 'rename', title: 'Other content' }, changeId), now = await look(mia, id)
        if (!isDone(again) || again['change'] !== first['change']) wrong.push(`${edit.edit} sent twice: ${answered(again)}`)
        if (!isRefusal(other) || other.refused !== 'invalid') wrong.push(`${edit.edit}, the ID used for something else: ${answered(other)}`)
        if (now.baseRevision !== numberIn(first) || now.baseRevision > basis.baseRevision + 1) wrong.push(`${edit.edit} was saved ${now.baseRevision - basis.baseRevision} times`)
        const left = await takesBack(boss, [idIn(first, 'change'), ...done])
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
          const reply = await every.ask(mia, id, basis, bad), example = isRefusal(reply) ? /The right form is like (\{.*\})$/s.exec(reply.message)?.[1] : undefined, said = example === undefined ? undefined : Example.parse(JSON.parse(example))
          if (!isRefusal(reply) || reply.refused !== 'invalid' || !reply.message.includes(field) || said?.edit !== edit.edit || !right.input.safeParse({ ...said, edit: undefined }).success) wrong.push(`${edit.edit}, ${field} in ${JSON.stringify(bad).slice(0, 200)}: ${answered(reply)}`)
        }
        if ((await look(mia, id)).baseRevision !== basis.baseRevision) wrong.push(`${edit.edit} changed something`)
        await takesBack(boss, done)
      }
      expect(wrong).toEqual([])
    }, 900_000)
  })
})
