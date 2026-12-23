import { Address, ArtifactId, placeFrom } from '@office/core'
import { joinedTypes, registryOf, serve } from '@office/server'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { notes, notesType } from '../server/notes-served.ts'

it('T10 U01 rejects competing document providers without changing another host registry [cap:WORK-K2]', async () => {
  const all = await joinedTypes(fontFolder),
    word = all.find((provider) => provider.name === 'document')
  if (word === undefined) throw new Error('Missing document engine')
  const office = registryOf(all),
    text = registryOf([notes])
  expect(() => registryOf([...all, notes])).toThrow(TypeError)
  expect(() => registryOf([notes, ...all])).toThrow(TypeError)
  expect(office.get('document')?.endings).toContain('docx')
  expect(text.get('document')?.endings).toEqual(['txt'])
  expect(word.open(word.empty('Report')).type).toBe('document')
})

it('T10 rejects a provider label that disagrees with the engine before loading any snapshot [cap:WORK-K2]', () => {
  expect(() => serve({ ...notesType, name: 'spreadsheet' })).toThrow(TypeError)
  expect(serve(notesType).name).toBe('document')
})

it('T10 checks complete Office and link groups from JavaScript and allows a provider without either [cap:WORK-K2]', () => {
  for (const member of ['endings', 'readOffice', 'writeOffice', 'links', 'linksShown']) {
    const definition = { ...notesType }
    expect(Reflect.deleteProperty(definition, member)).toBe(true)
    expect(() => serve(definition), member).toThrow(TypeError)
  }
  const { endings, readOffice, writeOffice, links, linksShown, ...plain } = notesType
  expect(endings).toEqual(['txt'])
  for (const handler of [readOffice, writeOffice, links, linksShown]) expect(handler).toBeTypeOf('function')
  const provider = serve(plain),
    original = provider.open(provider.empty('Memo')),
    reopened = provider.open(original.save())
  expect(provider.capabilities).toMatchObject({ office: false, links: false })
  expect(
    reopened.read({ what: 'outline', place: undefined, limit: 5, after: undefined, role: 'viewer' }),
  ).toMatchObject({ outline: [{ place: 'L1' }, { place: 'total' }] })
  expect(reopened.save()).toEqual(original.save())
  expect(reopened.writeOffice({ title: 'Memo', copy: 'full', format: 'office', place: undefined })).toHaveProperty(
    'refused',
    'unsupported',
  )
})

it('T10 builds the copy that a viewer may see only when the file has links to show [cap:WORK-K2]', () => {
  let copies = 0
  const counting = {
    ...notesType,
    snapshotFor: (...given: Parameters<typeof notesType.snapshotFor>) => {
      copies++
      return notesType.snapshotFor(...given)
    },
  }
  const without = serve({ ...counting, links: () => [], linksShown: () => [] })
  expect(without.open(without.empty('Memo')).linksShown('viewer', undefined)).toEqual([])
  expect(copies).toBe(0)
  const one = {
    id: 'l_1',
    shownAt: 'L1',
    shown: '7',
    artifact: ArtifactId.parse('a_1'),
    address: Address.parse('Sheet1!A1'),
    sourcePlace: placeFrom('w_1!r1c1'),
    revision: 1,
    mark: 'w_1!r1c1|7',
  }
  const linked = serve({ ...counting, links: () => [one], linksShown: () => [one] })
  expect(linked.open(linked.empty('Memo')).linksShown('viewer', undefined)).toHaveLength(1)
  expect(copies).toBe(1)
})
