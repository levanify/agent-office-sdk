import { isRefusal, type Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { openFiles, type Files } from './changed-in-office.ts'
import { judgeUpdatedLinks } from './linked-values.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const outcome = (reply: Reply | Refusal) => (isRefusal(reply) ? reply.refused : reply['status'])
const title = 'Slide 1/Title 1'
const waiting = { status: 'waiting_for_approval' }
const hidden = { refused: 'not_found' }
const denied = { refused: 'not_allowed' }
const slide = { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew X' }
const note = { edit: 'setNotes', slide: 'Slide 1', text: 'Forecast assumptions' }
const quote = (artifact: string) => ({ edit: 'linkTo', at: title, part: { find: 'X' }, artifact, address: 'Sheet1!B3' })
const copySlide = async (who: Caller, artifact: string) => ({
  edit: 'duplicateSlide',
  slide: 'Slide 1',
  from: { artifact, revision: numberIn(await who.read(artifact)) },
})
const share = (who: Caller, id: string, change: Readonly<Record<string, unknown>>) =>
  who.send('share', { id, change, changeId: who.changeId() })

describe('a larger audience for a saved deck', () => {
  let files: Files, boss: Caller, mia: Caller, ben: Caller, miaId: string, benId: string
  beforeAll(async () => {
    files = await openFiles()
    ;({ boss, mia } = files)
    ben = await joins(files.office, files.acme, 'ben', 'editor')
    miaId = good(await files.office.settings.me(mia.key)).person.id
    benId = good(await files.office.settings.me(ben.key)).person.id
  }, 60_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  const channels = async (who: Caller) => {
    const agent = await agentOf(who)
    return [who, overHttp(agent, files.origin).caller, overMcp(agent, files.origin)]
  }
  const give = async (id: string, to: string, role: string) => {
    good(await boss.approve(await share(boss, id, { kind: 'give', to, role })))
  }
  const deck = async (shared = false) => {
    const id = idIn(
      await boss.do('create', { type: 'deck', title: 'Revenue', ...(shared ? { in: files.acme.shared } : {}) }),
    )
    await boss.edit(id, [slide])
    return id
  }
  const model = async () => {
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Forecast' }))
    await boss.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['', 'Cloud'],
          ['2024', 310],
          ['2025', 777],
        ],
      },
    ])
    return id
  }
  const restricted = async () => {
    const id = await deck()
    await boss.edit(id, [note])
    good(await boss.approve(await share(boss, id, { kind: 'restrict', on: true })))
    await give(id, miaId, 'viewer')
    return id
  }
  const copy = async (who: Caller, from: string) =>
    idIn(await who.do('create', { type: 'deck', title: 'Copy', from, in: files.acme.shared }))

  it('P10 requires the owner and a human decision before a move to a wider workspace [cap:ACTION-SHARE]', async () => {
    const change = { kind: 'move', to: files.acme.shared }
    const id = await deck()
    for (const role of ['viewer', 'commenter', 'editor']) {
      await give(id, miaId, role)
      for (const who of await channels(mia)) expect(outcome(await share(who, id, change))).toBe('not_allowed')
    }
    expect(await ben.send('fetch', { id })).toMatchObject(hidden)
    for (const who of await channels(boss)) {
      const file = await deck()
      const input = { id: file, change, changeId: who.changeId() }
      const ask = await who.send('share', input)
      expect(ask).toMatchObject(waiting)
      if (who !== boss) expect(await who.approve(ask)).toMatchObject(denied)
      expect(await ben.send('fetch', { id: file })).toMatchObject(hidden)
      const approved = good(await boss.approve(ask))
      expect(await who.send('share', input)).toMatchObject({ status: 'done', change: idIn(approved, 'change') })
      expect(await ben.lines(file)).toEqual([slide.title])
    }
  }, 60_000)

  it('P10 keeps a viewer copy private until the restricted source owner can authorize its wider audience [cap:ACTION-SHARE]', async () => {
    const source = await restricted()
    const change = { kind: 'give', to: benId, role: 'viewer' }
    for (const who of await channels(mia)) {
      const id = await copy(who, source)
      expect(await mia.lines(id)).toEqual([slide.title])
      expect(await ben.send('fetch', { id })).toMatchObject(hidden)
      expect(outcome(await share(who, id, change))).toBe('not_allowed')
      expect(outcome(await share(who, await copy(who, id), change))).toBe('not_allowed')
      expect(await ben.send('fetch', { id })).toMatchObject(hidden)
    }
    const file = await copy(boss, source)
    const asked = await share(boss, file, change)
    expect(asked).toMatchObject(waiting)
    expect(await ben.send('fetch', { id: file })).toMatchObject(hidden)
    good(await boss.approve(asked))
    expect(await ben.lines(file)).toEqual([slide.title])
    expect(await ben.send('fetch', { id: source })).toMatchObject(hidden)
  }, 60_000)

  it('P10 omits speaker notes only when a destination editor cannot read them at source [cap:CMD-DECK-DUPLICATE-SLIDE]', async () => {
    const source = await deck()
    await boss.edit(source, [note])
    await give(source, miaId, 'editor')
    await give(source, benId, 'viewer')
    for (const who of await channels(mia)) {
      const into = await deck(true)
      const duplicate = await copySlide(who, source)
      const done = await who.edit(into, [duplicate])
      expect(JSON.stringify(done)).toContain('Copied without the speaker notes')
      expect(await ben.lines(into, { place: 'Slide 2' })).toEqual([slide.title])
      const own = idIn(await who.do('create', { type: 'deck', title: 'My slides' }))
      await who.edit(own, [duplicate])
      expect(await mia.lines(own)).toEqual([slide.title, note.text])
    }
    expect(await boss.lines(source)).toEqual([slide.title, note.text])
  }, 60_000)

  it('P10 waits before exposing private chart and statement values to deck readers [cap:CMD-DECK-LINK-TO]', async () => {
    const source = await model()
    for (const who of await channels(boss)) {
      const id = await deck(true)
      const asked = await who.tryEdit(id, [
        {
          edit: 'addChart',
          on: 'Slide 1',
          kind: 'column',
          name: 'Growth',
          data: { artifact: source, range: 'Sheet1!A1:B3' },
        },
        quote(source),
      ])
      expect(asked).toMatchObject(waiting)
      expect(await ben.lines(id)).toEqual([slide.title])
      expect(outcome(await boss.approve(asked))).toBe('done')
      judgeUpdatedLinks(await ben.read(id))
      expect(await ben.send('fetch', { id: source })).toMatchObject(hidden)
    }
  }, 60_000)

  it('P10 requires approval before review and keeps a rejected linked draft out of main [cap:CMD-DECK-LINK-TO]', async () => {
    const source = await model()
    for (const who of await channels(boss)) {
      const id = await deck(true)
      const draft = idIn(await who.edit(id, [quote(source)], { draft: 'new' }), 'draft')
      await mia.edit(id, [{ edit: 'setText', at: title, text: 'Published' }])
      const baseRevision = numberIn(await mia.read(id))
      const sees = () => mia.send('fetch', { id, what: 'content', draft })
      expect(await sees()).toMatchObject(hidden)
      const asked = await who.do('merge', { id, draft, baseRevision })
      expect(asked).toMatchObject(waiting)
      expect(await sees()).toMatchObject(hidden)
      good(await boss.approve(asked))
      expect(await mia.lines(id, { draft })).toEqual(['Revenue grew 777'])
      expect(await mia.do('merge', { id, draft, baseRevision, close: true })).toMatchObject({ status: 'closed' })
      expect(await sees()).toMatchObject(hidden)
      expect(await ben.lines(id)).toEqual(['Published'])
      expect(numberIn(await boss.read(id))).toBe(baseRevision)
    }
  }, 60_000)

  const copiedDraft = async (who: Caller, conflict: boolean) => {
    const source = await deck()
    await boss.edit(source, [note])
    await give(source, miaId, 'editor')
    await give(source, benId, 'editor')
    const id = await deck(true)
    const draft = idIn(
      await who.edit(id, [{ edit: 'setText', at: title, text: 'Draft headline' }, await copySlide(who, source)], {
        draft: 'new',
      }),
      'draft',
    )
    expect(await mia.lines(id, { draft, place: 'Slide 2' })).toEqual([slide.title, note.text])
    if (conflict) await ben.edit(id, [{ edit: 'setText', at: title, text: 'Published' }])
    await give(source, benId, 'viewer')
    return { id, draft, baseRevision: numberIn(await ben.read(id)) }
  }

  it('P10 rechecks source note visibility when sending a draft to a reviewer [cap:ACTION-SHARE]', async () => {
    for (const who of await channels(mia)) {
      const input = await copiedDraft(who, true)
      expect(outcome(await who.send('merge', { ...input, changeId: who.changeId() }))).toBe('not_allowed')
      expect(await ben.send('fetch', { id: input.id, draft: input.draft, what: 'content' })).toMatchObject(hidden)
      expect(await ben.lines(input.id)).toEqual(['Published'])
    }
  }, 60_000)

  it('P10 rechecks source note visibility when merging a private draft into a shared deck [cap:ACTION-SHARE]', async () => {
    for (const who of await channels(mia)) {
      const input = await copiedDraft(who, false)
      expect(outcome(await who.send('merge', { ...input, changeId: who.changeId() }))).toBe('not_allowed')
      expect(await ben.lines(input.id)).toEqual([slide.title])
      expect(numberIn(await ben.read(input.id))).toBe(input.baseRevision)
    }
  }, 60_000)
})
