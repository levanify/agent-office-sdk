import { isRefusal } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { openFiles, type Files } from './changed-in-office.ts'
import { answered, asks, everyEditOf, isDone, look, takesBack, type EveryEdit } from './every-edit-among-people.ts'
import { agentOf, idIn, joins, numberIn, type Caller } from './test-office.ts'

const types = { spreadsheet: sheet, deck, document: doc } as const
describe('every edit, with other people in the file', () => {
  let files: Files, boss: Caller, mia: Caller, vic: Caller, cole: Caller
  beforeAll(async () => {
    files = await openFiles()
    ;({ boss, mia } = files)
    vic = await joins(files.office, files.acme, 'vic', 'viewer')
    cole = await joins(files.office, files.acme, 'cole', 'commenter')
  }, 120_000)
  afterAll(() => files.close())

  describe.each(['spreadsheet', 'deck', 'document'] as const)('in a %s', (kind) => {
    let every: EveryEdit
    const roles = new Map<string, string>(types[kind].edits.map((e) => [e.name, e.role]))
    beforeAll(async () => { every = await everyEditOf(files, kind) }, 120_000)
    it('A05 A06 A07 A09 is tried here, also a new one', () => { expect(every.missing).toEqual([]) })
    it('A06 is refused for a person without the role it needs, and changes nothing', async () => {
      const wrong: string[] = [], reads = await agentOf(mia, true)
      for (const trial of every.trials) {
        const { id, edit, done } = await every.ready(trial), basis = await look(vic, id), comments = roles.get(edit.edit) === 'commenter'
        for (const who of [vic, reads]) { const reply = await asks(who, id, await look(who, id), edit); if (!isRefusal(reply) || reply.refused !== 'not_allowed') wrong.push(`${edit.edit} by a ${who === vic ? 'viewer' : 'reading agent'}: ${answered(reply)}`) }
        const reply = await asks(cole, id, await look(cole, id), edit)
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
        const { id, edit, done } = await every.ready(trial), basis = await look(mia, id), changeId = mia.changeId(), first = await asks(mia, id, basis, edit, changeId)
        if (!isDone(first)) { wrong.push(`${edit.edit}: ${answered(first)}`); await takesBack(boss, done); continue }
        const again = await asks(mia, id, basis, edit, changeId), other = await asks(mia, id, basis, { ...edit, edit: 'rename', title: 'Other content' }, changeId), now = await look(mia, id)
        if (!isDone(again) || again['change'] !== first['change']) wrong.push(`${edit.edit} sent twice: ${answered(again)}`)
        if (!isRefusal(other) || other.refused !== 'invalid') wrong.push(`${edit.edit}, the ID used for something else: ${answered(other)}`)
        if (now.baseRevision !== numberIn(first) || now.baseRevision !== basis.baseRevision + 1) wrong.push(`${edit.edit} was saved ${now.baseRevision - basis.baseRevision} times`)
        const left = await takesBack(boss, [idIn(first, 'change'), ...done])
        if (left !== undefined) wrong.push(`${edit.edit} cannot be taken back: ${left}`)
      }
      expect(wrong).toEqual([])
    }, 600_000)
  })
})
