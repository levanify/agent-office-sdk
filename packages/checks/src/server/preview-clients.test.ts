import { actionClient, isRefusal, type OfficeActionClient } from '@office/core'
import { OfficePackage, child, childrenOf } from '@office/ooxml'
import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { given, openFiles, sendBack } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, openOffice, type Caller } from './test-office.ts'

type Kind = 'document' | 'deck'
type Connect = (agent: Caller, origin: string) => OfficeActionClient
function savedSlides(file: OfficePackage) {
  const main = 'ppt/presentation.xml'
  const references = file.relations(main)
  return childrenOf(child(file.xml(main), 'p:sldIdLst'), 'p:sldId').map((slide) => {
    const ref = references.find((one) => one.id === slide.attributes['r:id'])
    if (ref === undefined || ref.external) throw Error('Missing saved slide')
    const xml = file.text(ref.target)
    if (xml === undefined) throw Error('Missing saved slide body')
    return { target: ref.target, title: ['Income', 'Expenses'].find((label) => xml.includes('>' + label + '<')) }
  })
}
async function recover(type: Kind, surface: 'sdk' | 'http' | 'mcp', connect: Connect) {
  const files = await openFiles()
  try {
    const { boss, mia, office, origin, place, acme } = files
    const id = idIn(await boss.do('create', { type, title: 'Archive', in: acme.shared }))
    const actor = await agentOf(mia)
    const client = connect(actor, origin)
    const rows: {
      readonly operation: string
      readonly surface: string
      readonly expected: unknown
      readonly actual: unknown
    }[] = []
    function compare(operation: string, expected: unknown, actual: unknown) {
      expect(actual, type + ' ' + surface + ' ' + operation).toEqual(expected)
      rows.push({ operation, surface, expected, actual })
    }
    if (type === 'document') {
      await boss.edit(id, [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Income' }, { paragraph: 'Expenses' }] },
      ])
      await boss.edit(id, [{ edit: 'addFootnote', at: 'paragraph 1', behind: 'Income', text: 'Gross revenue' }])
    } else {
      await boss.edit(id, [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Income', notes: 'Gross revenue' },
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Expenses', notes: 'Operating costs' },
      ])
    }
    const current = async () => numberIn(await boss.read(id, { what: 'outline' }))
    const prior = await current()
    if (type === 'document')
      await boss.edit(id, [{ edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } }])
    else await boss.edit(id, [{ edit: 'moveSlides', slides: ['Slide 2'], where: 'start' }])
    const baseRevision = await current()
    const before = type === 'document' ? ['section 1'] : ['Income', 'Expenses']
    const after = type === 'document' ? ['section 1', 'section 2'] : ['Expenses', 'Income']
    const outline = async (reader: OfficeActionClient, artifact: string, revision?: number) => {
      const result = good(
        await reader.act('fetch', { id: artifact, what: 'outline', ...(revision === undefined ? {} : { revision }) }),
      )
      if (revision !== undefined) expect(result.revision).toBe(revision)
      return type === 'document'
        ? result.outline?.filter((row) => row.place.startsWith('section ')).map((row) => row.place)
        : result.outline?.filter((row) => row.place !== 'Deck').map((row) => row.title.split(' (')[0])
    }
    compare('saved order', before, await outline(client, id, prior))
    compare('current order', after, await outline(client, id))
    const restore = { id, revision: prior, baseRevision, changeId: actor.changeId() }
    const guest = await joins(office, acme, 'guest', 'viewer')
    const other = (await company(office, 'outside')).boss
    for (const [label, user, reason] of [
      ['viewer', guest, 'not_allowed'],
      ['foreign', other, 'not_found'],
    ] as const) {
      const who = await agentOf(user)
      const caller = connect(who, origin)
      const read = await caller.act('fetch', { id, what: 'outline', revision: prior })
      compare(label + ' preview', reason, isRefusal(read) ? read.refused : 'read')
      const attempt = await caller.act('restore', { ...restore, changeId: who.changeId() })
      compare(label + ' restore', reason, isRefusal(attempt) ? attempt.refused : 'restored')
    }
    for (const [name, change, why] of [
      ['stale preview', { baseRevision: prior }, 'changed_since'],
      ['future revision', { revision: baseRevision + 1 }, 'invalid'],
    ] as const) {
      const result = await client.act('restore', { ...restore, ...change, changeId: actor.changeId() })
      compare(name, why, isRefusal(result) ? result.refused : 'restored')
    }
    compare('unmodified after refusals', baseRevision, await current())
    const result = good(await client.act('restore', restore))
    const retry = good(await client.act('restore', restore))
    const change = idIn(result, 'change')
    compare(
      'one durable restore',
      [baseRevision + 1, true, baseRevision + 1],
      [result.revision, retry.change === change, await current()],
    )
    compare('restored order', before, await outline(client, id))
    const bytes = await given(boss, id)
    const archive = OfficePackage.open(bytes)
    if (type === 'document') {
      const page = archive.text('word/document.xml') ?? ''
      compare(
        'restored section and footnote',
        [1, true, true],
        [
          page.match(/<w:sectPr\b/g)?.length,
          page.includes('w:footnoteReference'),
          archive.text('word/footnotes.xml')?.includes('Gross revenue'),
        ],
      )
    } else {
      const notes = good(await client.act('fetch', { id, what: 'content', place: 'Slide 1/Notes' }))
      compare(
        'restored speaker notes',
        ['Gross revenue'],
        notes.text?.map((row) => row.text),
      )
    }
    const copy = idIn(good(await sendBack(boss, type === 'document' ? 'docx' : 'pptx', bytes, { in: acme.shared })))
    compare('round trip order', before, await outline(client, copy))
    const undone = good(await client.act('undo', { of: [change], changeId: actor.changeId() }))
    compare('undo restores intervening order', after, await outline(client, id))
    good(await client.act('undo', { of: [idIn(undone, 'change')], changeId: actor.changeId() }))
    compare('redo recovers original order', before, await outline(client, id))
    const reopened = openOffice(place, {
      types: await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
      origin,
      server: 'reopened',
    })
    try {
      const original = await given(boss.on(reopened), id, { revision: baseRevision })
      const recovered = await given(boss.on(reopened), id)
      const part = type === 'document' ? 'word/document.xml' : 'ppt/presentation.xml'
      const restored = OfficePackage.open(recovered).text(part)
      compare('reopened restore', true, restored !== undefined && restored === archive.text(part))
      const earlier = OfficePackage.open(original)
      if (type === 'deck') {
        const previous = savedSlides(earlier)
        const published = savedSlides(OfficePackage.open(recovered))
        expect(previous.map((s) => s.title)).toEqual(after)
        expect(published.map((s) => s.title)).toEqual(before)
        expect(new Set(previous.map((s) => s.target)).size).toBe(after.length)
        expect(published).toEqual(savedSlides(archive))
        compare(
          'reopened intervening revision',
          after,
          previous.map((s) => s.title),
        )
      } else compare('reopened intervening revision', true, earlier.text(part) !== restored)
    } finally {
      await reopened.close()
    }
    process.stdout.write('SAVED_' + type.toUpperCase() + '_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map(({ operation, actual }) => [operation, actual])
  } finally {
    await files.close()
  }
}
async function transports(type: Kind) {
  const http = await recover(type, 'http', (who, origin) =>
    actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
  )
  const mcp = await recover(type, 'mcp', (who, origin) =>
    actionClient((name, body) => overMcp(who, origin).send(name, body)),
  )
  expect(mcp).toEqual(http)
  return mcp
}
it('E07 P05 restores document history with the installed SDK [cap:DO-59]', async () => {
  expect(await withInstalledClient(async (connect) => recover('document', 'sdk', connect))).toHaveLength(17)
}, 120000)
it('E07 P05 compares document recovery and history rights on HTTP and MCP [cap:DO-59]', async () => {
  expect(await transports('document')).toHaveLength(17)
}, 120000)
it('E07 P05 restores deck history with the installed SDK [cap:SL-53]', async () => {
  expect(await withInstalledClient(async (connect) => recover('deck', 'sdk', connect))).toHaveLength(17)
}, 120000)
it('E07 P05 compares deck recovery and history rights on HTTP and MCP [cap:SL-53]', async () => {
  expect(await transports('deck')).toHaveLength(17)
}, 120000)
