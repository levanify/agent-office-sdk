import { z } from 'zod'
import { fileKinds, fileKindForName, fileFormats } from '@office/core'
import { joinedTypes, serve } from '@office/server'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { notesType } from '../server/notes-served.ts'

it('U01 F02 D06 W01 matches customer import choices with all three deployed file readers', async () => {
  const types = await joinedTypes(fontFolder)
  expect(types.map((type) => type.name)).toEqual(fileKinds)
  const all = new Set<string>()
  for (const type of types) {
    expect(type.endings).toEqual(fileFormats[type.name].endings)
    expect(type.capabilities).toMatchObject({ office: true, pages: true, links: true, citations: true, view: true })
    for (const ending of type.endings) {
      expect(all.has(ending)).toBe(false)
      all.add(ending)
      expect(fileKindForName('A.b.' + ending.toUpperCase())).toBe(type.name)
    }
  }
  expect(all.has('ods')).toBe(true)
  expect(all.has('odt')).toBe(true)
  expect(all.has('xls')).toBe(true)
  expect(all.has('xlsb')).toBe(true)
  expect(all.has('doc')).toBe(true)
  expect(all.has('ppt')).toBe(true)
  expect(all.size).toBe(21)
  for (const name of ['a.CONSTRUCTOR', 'a.__proto__', 'a.xlsx.zip', 'xlsx', 'file.'])
    expect(fileKindForName(name)).toBeUndefined()
})

it('U01 an engine without Office or page providers cannot advertise or serve those formats', () => {
  const { endings, readOffice, writeOffice, pages, seen, links, linksShown, cites, valueAt, ...basic } = notesType
  expect(endings).toEqual(['txt'])
  expect(seen).toBeUndefined()
  for (const provider of [readOffice, writeOffice, pages, links, linksShown, cites, valueAt])
    expect(provider).toBeTypeOf('function')
  const type = serve(basic),
    file = type.open(type.empty('Test'))
  expect(type.endings).toEqual([])
  expect(type.capabilities).toMatchObject({
    office: false,
    pages: false,
    links: false,
    citations: false,
    view: false,
    values: false,
  })
  expect(type.readOffice(new Uint8Array(), 'Test.txt')).toMatchObject({ refused: 'unsupported' })
  expect(file.writeOffice({ title: 'Test', copy: 'full', format: 'office', place: undefined })).toMatchObject({
    refused: 'unsupported',
  })
  expect(file.pages(undefined, 'Test')).toMatchObject({ refused: 'unsupported' })
  expect(file.seen(undefined)).toMatchObject({ refused: 'unsupported' })
  expect(file.links()).toEqual([])
  expect(file.linksShown('viewer', undefined)).toEqual([])
  expect(file.cites()).toEqual([])
  expect(file.valueAt('unknown')).toBeUndefined()
  expect(file.save()).toEqual(type.empty('Test'))
})

it('U01 T16 publishes a serializable input schema for every public edit', async () => {
  for (const type of await joinedTypes(fontFolder)) {
    for (const edit of type.edits.filter((e) => e.isSaid)) {
      const schema = z.toJSONSchema(edit.input, { io: 'input' })
      expect(JSON.stringify(schema), type.name + '.' + edit.name).toContain('"$schema"')
    }
  }
})
