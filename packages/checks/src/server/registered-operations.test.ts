import { actionClient, defineType } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { serve } from '@office/server'
import { sheet } from '@office/sheet'
import { it, expect } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { notesCore, setLine } from './notes-edits.ts'
import type { Notes, NotesReader } from './notes-model.ts'
import { notesType } from './notes-served.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, makePlace, openOffice, type Caller } from './test-office.ts'

async function operations(who: Caller, id: string, size: number) {
  const client = actionClient((name, body) => who.send(name, body))
  const names = []
  let after: string | undefined
  do {
    const page = good(
      await client.act('fetch', { id, what: 'capabilities', limit: 17, ...(after === undefined ? {} : { after }) }),
    )
    if (page.operations === undefined) throw Error('No operation list')
    for (const { id: operation, name, version, role, permission, action } of page.operations) {
      names.push({ id: operation, name, version, role, permission, action })
    }
    expect(names.length).toBeLessThanOrEqual(size)
    after = page.next
  } while (after !== undefined)
  return names
}

it('T12 lists every public Office edit with its role and version over typed HTTP and MCP calls [cap:ACTION-FETCH]', async () => {
  const files = await openFiles()
  try {
    const agent = await agentOf(files.boss)
    for (const type of [sheet, doc, deck]) {
      const ownerOnly = type.edits.filter((edit) => edit.role === 'owner').map((edit) => edit.name)
      expect(ownerOnly).toEqual(
        type.name === 'spreadsheet' ? ['rangePolicy'] : type.name === 'document' ? ['form'] : [],
      )
      const expected = type.edits
        .filter((edit) => !ownerOnly.includes(edit.name))
        .map(({ name, version, role }) => ({
          id: type.name + '.' + name,
          name,
          version,
          role,
          action: 'edit',
          permission: 'requires_file',
        }))
        .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))
      expect(new Set(expected.map((item) => item.id)).size).toBe(expected.length)
      for (const who of [agent, overHttp(agent, files.origin).caller, overMcp(agent, files.origin)]) {
        expect(await operations(who, type.name, expected.length)).toEqual(expected)
        for (const place of ['addWorkspace', 'deleteOrganisation', 'giveOwner']) {
          expect(await who.send('fetch', { what: 'capabilities', id: type.name, place })).toHaveProperty(
            'refused',
            'invalid',
          )
        }
      }
    }
  } finally {
    await files.close()
  }
}, 120000)

it('T12 exposes an added provider edit with an executable example and keeps private inverses hidden [cap:WORK-K2]', async () => {
  const place = await makePlace()
  const before = notesCore.edits.filter((edit) => edit.name !== setLine.name)
  const registry = (add: boolean) =>
    serve<NotesReader, Notes>({
      ...notesType,
      common: ['insertLine'],
      core: defineType<NotesReader, Notes>()({ ...notesCore, edits: add ? [...before, setLine] : before }),
    })
  const office = openOffice(place, { types: [registry(true)] })
  try {
    expect(registry(false).edits.some((edit) => edit.name === setLine.name)).toBe(false)
    const { port } = await office.listen({ port: 0 })
    const origin = 'http://127.0.0.1:' + port
    const { boss } = await company(office, 'provider')
    const agent = await agentOf(boss)
    const id = await boss.note('Note', ['Before'])
    const ask = { id, what: 'capabilities', place: 'document.setLine' }
    const editor = overMcp(agent, origin)
    const detail = good(await editor.send('fetch', ask))
    const [command] = Schema.decodeUnknownSync(
      Schema.Array(
        Schema.Struct({
          name: Schema.Literal('setLine'),
          permission: Schema.Literal('allowed'),
          schema: Schema.Struct({ type: Schema.Literal('object') }),
          example: Schema.Struct({
            edit: Schema.Literal('setLine'),
            at: Schema.String,
            to: Schema.Struct({ text: Schema.String }),
          }),
        }),
      ).check(Schema.isBetweenLength(1, 1)),
    )(detail['operations'])
    if (command === undefined) throw Error('Missing provider example')
    const readOnly = overHttp(await agentOf(boss, true), origin).caller
    expect(await readOnly.do('fetch', ask)).toMatchObject({ operations: [{ permission: 'denied' }] })
    expect(await readOnly.tryEdit(id, [command.example])).toHaveProperty('refused', 'not_allowed')
    expect(await boss.lines(id)).toEqual(['Before'])
    await editor.edit(id, [command.example])
    expect(await boss.lines(id)).toEqual(['Hello'])
    for (const inverse of notesCore.inverses)
      expect(await editor.send('fetch', { ...ask, place: inverse.name })).toHaveProperty('refused', 'invalid')
  } finally {
    await office.close()
    await place.drop()
  }
}, 60000)

it('P10 T12 withholds owner range management from direct and remote agents [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const id = await sheetWith(files.boss, 'Permissions', [[7]], files.acme.shared)
    const agent = await agentOf(files.boss)
    for (const caller of [agent, overHttp(agent, files.origin).caller, overMcp(agent, files.origin)]) {
      for (const what of ['edits', 'capabilities']) {
        expect(await caller.send('fetch', { what, id, place: 'rangePolicy' })).toHaveProperty('refused', 'invalid')
      }
      expect(await caller.tryEdit(id, [{ edit: 'rangePolicy', range: 'Sheet1!A1', grants: [] }])).toHaveProperty(
        'refused',
        'not_allowed',
      )
    }
  } finally {
    await files.close()
  }
}, 120000)
