import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { ActionName } from '@office/core'
import type { Office } from '@office/server'
import {
  whomOf,
  company,
  good,
  idIn,
  joins,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from '../server/test-office.ts'

interface Asked {
  readonly name: ActionName
  readonly input: Readonly<Record<string, unknown>>
  readonly files: readonly string[]
}
describe('a call that comes again after somebody has lost a file that its answer was about', () => {
  let place: Place, office: Office, acme: Company, otto: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    otto = await joins(office, acme, 'otto')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const shares = async (id: string, change: Readonly<Record<string, unknown>>): Promise<void> => {
    const { boss } = acme,
      reply = good(await boss.send('share', { id, change, changeId: boss.changeId() }))
    if (reply['status'] === 'waiting_for_approval') good(await boss.approve(reply))
  }
  const gives = (id: string, role: string): Promise<void> =>
      shares(id, { kind: 'give', to: whomOf(acme, 'otto'), role }),
    takes = (id: string): Promise<void> => shares(id, { kind: 'remove', from: whomOf(acme, 'otto') })
  const secret = async (title: string): Promise<string> => {
    const id = await acme.boss.note(title, ['plumword', 424_242])
    await gives(id, 'editor')
    return id
  }
  const line = (text: string) => [{ edit: 'setLine', at: 'L1', to: { text } }]
  const both = async (): Promise<{ readonly request: string; readonly files: readonly string[] }> => {
    const files = [await secret('Plum one'), await secret('Plum two')] as const,
      first = await otto.edit(files[0], line('quinceword')),
      request = idIn(first, 'request'),
      look = await otto.do('fetch', { id: files[1], what: 'content', request, seen: [idIn(first, 'seen')] })
    await otto.do('edit', {
      id: files[1],
      request,
      seen: [idIn(look, 'seen')],
      baseRevision: numberIn(look),
      edits: line('quinceword'),
    })
    return { request, files }
  }
  const asks: Readonly<Record<string, () => Promise<Asked>>> = {
    'an edit': async () => {
      const id = await secret('Plum'),
        look = await otto.read(id)
      return {
        name: 'edit',
        files: [id],
        input: {
          id,
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: numberIn(look),
          edits: line('quinceword'),
        },
      }
    },
    'the undo of one change': async () => {
      const id = await secret('Plum')
      return { name: 'undo', files: [id], input: { of: [idIn(await otto.edit(id, line('quinceword')), 'change')] } }
    },
    'the undo of a request in two files': async () => {
      const { request, files } = await both()
      return { name: 'undo', files, input: { of: [request] } }
    },
    'an undo that became a draft': async () => {
      const { request, files } = await both()
      for (const id of files) await acme.boss.edit(id, line('later'))
      return { name: 'undo', files, input: { of: [request] } }
    },
    'a restore': async () => {
      const id = await secret('Plum'),
        before = numberIn(await otto.read(id))
      await otto.edit(id, line('quinceword'))
      return { name: 'restore', files: [id], input: { id, revision: before, baseRevision: before + 1 } }
    },
    'a merge': async () => {
      const id = await secret('Plum'),
        draft = idIn(await otto.edit(id, line('quinceword'), { draft: 'new' }), 'draft')
      return { name: 'merge', files: [id], input: { id, draft, baseRevision: numberIn(await otto.read(id)) } }
    },
    'a merge that has to be reviewed': async () => {
      const id = await secret('Plum'),
        draft = idIn(await otto.edit(id, line('quinceword'), { draft: 'new' }), 'draft')
      await acme.boss.edit(id, line('later'))
      return { name: 'merge', files: [id], input: { id, draft, baseRevision: numberIn(await otto.read(id)) } }
    },
  }
  it.each(Object.entries(asks))(
    'P04 gives nothing of %s once the access to any file of it has ended, and all of it when it is back',
    async (_, make) => {
      const { name, input, files } = await make(),
        whole = { ...input, changeId: otto.changeId() },
        first = good(await otto.send(name, whole)),
        again = () => otto.send(name, whole)
      const { seen: _seen, ...answer } = first
      expect(await again(), 'while nothing has changed').toMatchObject({ status: answer['status'] })
      for (const file of files) {
        await takes(file)
        const shown = await again()
        expect(shown).toMatchObject({ refused: 'not_found' })
        for (const word of ['plumword', 'quinceword', '424242', 'Plum', file])
          expect([word, JSON.stringify(shown).includes(word)]).toEqual([word, false])
        await gives(file, 'editor')
        expect(await again(), 'with access again').toMatchObject({ status: answer['status'] })
      }
    },
    60_000,
  )
  it('P04 gives nothing of an undo to somebody who may only look now', async () => {
    const { request, files } = await both(),
      whole = { of: [request], changeId: otto.changeId() }
    good(await otto.send('undo', whole))
    await takes(files[1] ?? '')
    await gives(files[1] ?? '', 'viewer')
    expect(await otto.send('undo', whole)).toMatchObject({ refused: 'not_found' })
  }, 60_000)
})
