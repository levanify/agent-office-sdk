import { afterEach, describe, expect, it, vi } from 'vitest'
import { Lifetime } from '@office/draw/editor'
import { SmallOffice } from './small-office-cases.ts'
import { pause, until } from './small-answer-cases.ts'
import { SmallServer } from './small-server-cases.ts'
import { promised } from './page-runner.ts'

const idle = (): void => undefined
afterEach(() => {
  vi.unstubAllGlobals()
})

describe('the workspace behind its screens', () => {
  it('R02 keeps a tab until everything in it is saved', async () => {
    const it = new SmallOffice()
    it.office.wake()
    await it.opened('a_1')
    it.type('a_1', 'a', 7)
    it.office.close('a_1')
    expect(it.office.view().tabs).toEqual(['a_1'])
    await until(() => it.office.view().tabs.length === 0, 'it is closed')
    expect(it.server.changes.length).toBe(1)
    it.office.rest()
  })
  it('R02 finishes the words in every file before it signs out, also behind a file that cannot be finished', async () => {
    const it = new SmallOffice()
    it.office.wake()
    it.connection.file('a_1')
    await it.opened('a_2')
    const file = it.fileOf('a_2').view()
    if (file.state !== 'open') throw new Error('It is not open')
    const draft = file.opened.host.begin({
      place: 'a',
      was: '1',
      finish: () => {
        draft.send([{ edit: 'write', key: 'a', value: 7 }], 'Wrote 7')
      },
      refused: idle,
    })
    draft.typed('7')
    it.connection.kept.put(new Map([['a_1', [{ place: 'b', text: 'My words', message: undefined }]]]))
    await expect(promised(it.connection.signOut)).rejects.toMatchObject({ reason: 'unsaved' })
    await until(() => it.server.changes.length === 1, 'the words in the other file are saved')
    it.office.rest()
  })
  it('R02 asks before it closes a file that cannot be saved, and goes on trying', async () => {
    const it = new SmallOffice()
    it.office.wake()
    const view = await it.opened('a_1')
    it.server.goAway('away')
    it.type('a_1', 'a', 7)
    it.office.close('a_1')
    await until(() => it.connection.leaving.view().length === 1, 'it asks')
    expect(it.connection.leaving.view()[0]).toMatchObject({ id: 'a_1', title: 'Plan' })
    expect(it.connection.leaving.view()[0]?.why).toContain('cannot be reached')
    it.connection.stay('a_1')
    expect([it.office.view().tabs, it.connection.leaving.view()]).toEqual([['a_1'], []])
    it.server.comeBack()
    await until(() => view().waiting === 0, 'it is saved after all')
    expect(it.server.changes.length).toBe(1)
    it.server.goAway('away')
    it.type('a_1', 'a', 8)
    it.office.close('a_1')
    await until(() => it.connection.leaving.view().length === 1, 'it asks again')
    it.connection.leaveAnyway('a_1')
    expect([it.office.view().tabs, it.connection.leaving.view()]).toEqual([[], []])
    it.office.rest()
  })
  it('R02 keeps a file open that the person decided to keep, also when its answer comes after that', async () => {
    let wait = 1
    const it = new SmallOffice(new SmallServer(() => wait))
    it.office.wake()
    const view = await it.opened('a_1')
    wait = 150
    it.type('a_1', 'a', 7)
    it.office.close('a_1')
    it.office.close('a_1')
    expect(it.connection.leaving.view()[0]?.why).toContain('still being saved')
    it.connection.stay('a_1')
    await until(() => view().waiting === 0, 'it is saved')
    await pause(20)
    expect(it.office.view().tabs).toEqual(['a_1'])
    it.office.close('a_1')
    expect(it.office.view().tabs).toEqual([])
    it.office.rest()
  })
  it('R02 finishes the work after the workspace has left the page, and R06 then leaves nothing behind', async () => {
    const it = new SmallOffice(),
      asked = (): boolean => {
        const event = new Event('beforeunload', { cancelable: true })
        window.dispatchEvent(event)
        return event.defaultPrevented
      }
    it.office.wake()
    await it.opened('a_1')
    it.server.goAway('away')
    it.type('a_1', 'a', 7)
    it.office.rest()
    await pause(1_700)
    expect(asked()).toBe(true)
    it.server.comeBack()
    await until(() => it.server.changes.length === 1 && it.server.lines === 0, 'saved and closed')
    expect(asked()).toBe(false)
  })
  it('G07 shows a file that somebody adds after the workspace was away from the page for a while', async () => {
    const it = new SmallOffice(),
      list = it.connection.library.inside.of('w_1'),
      shows = (title: string): boolean => {
        const now = list.view()
        return now.state === 'ready' && now.value.entries.some((entry) => entry.title === title)
      }
    for (const person of ['ben', 'cem']) {
      const leaves = it.office.wake(),
        life = new Lifetime()
      life.follow(list.subscribe, idle)
      await until(() => shows('Private to ana') || shows('Private to ben'), 'the list is there')
      await pause(50)
      it.becomes(person)
      it.server.filesChanged('w_1')
      await until(() => shows(`Private to ${person}`), `the file of ${person} is in the list`)
      expect(shows('Private to ana')).toBe(false)
      life.close()
      leaves()
      await pause(1_700)
    }
  })
  it('R02 keeps a file with unsaved work on the page, however many others are looked at', async () => {
    const it = new SmallOffice()
    it.office.wake()
    await it.opened('a_1')
    for (const id of ['a_2', 'a_3', 'a_4', 'a_5']) await it.opened(id)
    expect(it.office.view().recent).toEqual(['a_5', 'a_4', 'a_3', 'a_2'])
    it.server.goAway('away')
    it.type('a_2', 'a', 7)
    it.office.open('a_6')
    it.office.open('a_7')
    expect(it.office.view().recent).toContain('a_2')
    it.office.rest()
  })
  it('E05 keeps the words with a file that cannot be opened again, asks before it throws them away, and signs nobody out', async () => {
    const it = new SmallOffice()
    it.office.wake()
    const view = await it.opened('a_1'),
      file = it.fileOf('a_1'),
      now = file.view()
    if (now.state !== 'open') throw new Error('It is open')
    now.opened.host.begin({ place: 'a', was: '', finish: () => undefined, refused: () => undefined }).typed('My words')
    expect(view().unfinished).toBe(1)
    it.server.become('viewer')
    it.server.answerOnly([500, 'took_too_long'])
    it.server.cut()
    await until(() => file.view().state === 'failed', 'it cannot be opened')
    const words = (): readonly string[] | undefined =>
      it.connection.kept
        .view()
        .get('a_1')
        ?.map(({ text }) => text)
    expect([file.view(), words(), it.connection.isUnsaved('a_1')]).toMatchObject([
      { failure: { reason: 'took_too_long' } },
      ['My words'],
      true,
    ])
    it.office.close('a_1')
    expect([it.office.view().tabs, it.connection.leaving.view()[0]?.why]).toEqual([
      ['a_1'],
      expect.stringContaining('was not saved'),
    ])
    it.connection.stay('a_1')
    await expect(promised(it.connection.signOut)).rejects.toMatchObject({ reason: 'unsaved' })
    it.server.answerOnly(undefined)
    it.connection.again('a_1')
    expect(words()).toEqual(['My words'])
    const after = await it.opened('a_1')
    expect([after().kept.map(({ text }) => text), words()]).toEqual([['My words'], undefined])
    it.office.rest()
  })
  it('R02 signs nobody out while something is not saved', async () => {
    const it = new SmallOffice()
    it.office.wake()
    await it.opened('a_1')
    it.server.goAway('away')
    it.type('a_1', 'a', 7)
    await expect(promised(it.connection.signOut)).rejects.toMatchObject({ reason: 'unsaved' })
    expect([it.office.view().tabs, it.connection.session.view().state]).toEqual([['a_1'], 'in'])
    it.server.comeBack()
    await until(() => it.server.changes.length === 1, 'saved')
    await promised(it.connection.signOut)
    expect([it.office.view().tabs, it.connection.session.view()]).toEqual([[], { state: 'out', was: undefined }])
    it.office.rest()
  })
  it('U01 opens the file that takes the place of a closed one, also when it was only offered', async () => {
    const it = new SmallOffice()
    it.office.wake()
    await it.opened('a_1')
    it.office.offer('a_2')
    it.office.close('a_1')
    expect(it.office.view().screen).toEqual({ at: 'file', id: 'a_2' })
    await until(() => it.fileOf('a_2').view().state === 'open', 'it opens')
    it.office.rest()
  })
  it('P05 never opens what an editor saw for somebody who became a viewer meanwhile', async () => {
    const it = new SmallOffice()
    it.server.writeElsewhere('secret', 99)
    it.office.wake()
    const before = await it.opened('a_1')
    expect(before().reader.values.get('secret')).toBe(99)
    const states: string[] = [],
      file = it.fileOf('a_1')
    new Lifetime().follow(file.subscribe, () => {
      states.push(file.view().state)
    })
    it.server.become('viewer')
    it.server.cut()
    await until(() => states.includes('open'), 'it is open again')
    const after = await it.opened('a_1')
    expect(states).toEqual(['opening', 'open'])
    expect([after().role, after().reader.values.get('secret')]).toEqual(['viewer', undefined])
    it.office.rest()
  })
  it('V09 says on an open page who closed the organisation, and where else the person can work', async () => {
    const it = new SmallOffice(),
      { session } = it.connection,
      says = 'One is closed, because Olga asked to delete it'
    it.office.wake()
    await it.opened('a_1')
    it.closes(says)
    await promised(session.look)
    expect(session.view()).toMatchObject({ state: 'out', was: { organisation: { id: 'o_1' } }, why: says })
    await promised(session.again)
    expect(session.view()).toMatchObject({ state: 'out', why: says })
    await until(() => {
      const now = session.view()
      return now.state === 'out' && now.places?.length === 2
    }, 'the other places are known')
    expect(session.view()).toMatchObject({
      places: [{ id: 'o_1' }, { id: 'o_2' }],
      was: { organisation: { id: 'o_1' } },
    })
    it.closes(undefined)
    await promised(session.workIn('o_1'))
    expect(session.view()).toMatchObject({ state: 'in', me: { organisation: { id: 'o_1' } } })
    expect(it.office.view().tabs).toEqual(['a_1'])
    it.office.rest()
  })
  it('V07 offers no change of an open file while nothing can be changed, and offers it again afterwards', async () => {
    const it = new SmallOffice(),
      { session } = it.connection
    it.office.wake()
    const view = await it.opened('a_1')
    expect([view().role, view().hasRole]).toEqual(['editor', 'editor'])
    it.onlyReads(true)
    await promised(session.look)
    await until(() => view().role === 'viewer' && view().connected, 'it only shows')
    expect(view().hasRole).toBe('editor')
    it.type('a_1', 'a', 7)
    expect(view().waiting).toBe(0)
    it.onlyReads(false)
    await promised(session.look)
    await until(() => view().role === 'editor' && view().connected, 'it can be changed')
    it.type('a_1', 'a', 8)
    await until(() => it.server.changes.length === 1 && view().waiting === 0, 'it is saved')
    it.office.rest()
  })
  it('P04 shows nothing of the person before to the next one', async () => {
    const it = new SmallOffice(),
      { library, people } = it.connection
    it.office.wake()
    await it.opened('a_1')
    const life = new Lifetime(),
      lists = [library.bin, library.shared, library.workspaces, people]
    for (const list of lists) life.follow(list.subscribe, idle)
    await until(() => lists.every((one) => one.view().state === 'ready'), 'Ana sees them')
    life.close()
    const late = promised(it.connection.calls.act('search', { limit: 1 }))
    it.becomes('ben')
    it.connection.signedInAgain()
    await until(() => it.connection.session.me?.person.id === 'ben', 'Ben is here')
    expect(lists.map((one) => one.view().state)).toEqual(['loading', 'loading', 'loading', 'loading'])
    expect([it.office.view().tabs, library.known.view().size, it.office.places.view()]).toEqual([[], 0, {}])
    await Promise.allSettled([late])
    it.office.rest()
  })
  it('P04 throws away an answer that was meant for the person before', async () => {
    const it = new SmallOffice()
    it.office.wake()
    await until(() => it.connection.session.me !== undefined, 'Ana is here')
    const late = promised(it.connection.calls.act('fetch', { id: 'a_1', what: 'outline', limit: 1 }))
    it.connection.calls.forgetPerson()
    await expect(late).rejects.toMatchObject({ reason: 'someone_else' })
    it.office.rest()
  })
  it('U08 opens a file clicked during sign-in without asking for the person on the expired session', async () => {
    const next = Promise.withResolvers<string>(),
      it = new SmallOffice(new SmallServer(), () => next.promise)
    it.holdMe()
    it.office.renew()
    it.office.wake()
    it.office.open('a_1')
    expect(it.asked).toBe(0)
    next.resolve('renewed')
    await until(() => it.asked === 1, 'the renewed session asks for the person')
    it.answerMe(0, 'ana')
    await until(() => it.fileOf('a_1').view().state === 'open', 'the clicked file opens')
    it.office.rest()
  })
  it('P01 does not let an old answer bring back the person before', async () => {
    const it = new SmallOffice(),
      { session } = it.connection
    it.holdMe()
    const first = promised(session.who),
      second = promised(session.again)
    await until(() => it.asked === 2, 'both were asked')
    it.answerMe(1, 'ben')
    await second
    it.answerMe(0, 'ana')
    await first
    expect(session.me?.person.id).toBe('ben')
    const third = promised(session.again)
    await until(() => it.asked === 3, 'asked again')
    await promised(session.signOut)
    it.answerMe(2, 'ben')
    await third
    expect(session.view()).toEqual({ state: 'out', was: undefined })
  })
})
