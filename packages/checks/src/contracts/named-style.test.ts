import { readFileSync } from 'node:fs'
import { jsonSchema, readAs, isRefusal, type Refusal } from '@office/core'
import { doc, documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
import { takesDifferently } from './differences.ts'
import { Saved } from './saved-contract.ts'

const host = { context: shelfContext },
  kind = 'paragraph'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('W01 C01 keeps all prior setNamedStyle inputs and the exact four name schemas [cap:CMD-DOCUMENT-SET-NAMED-STYLE]', () => {
  const previous = new URL('../../contract/2026-12-19.json', import.meta.url)
  const saved = Schema.decodeUnknownSync(Saved)(JSON.parse(readFileSync(previous, 'utf8')))
  const old = saved.edits['document']?.find((one) => one.name === 'setNamedStyle')
  const edit = doc.listed('setNamedStyle')
  if (old === undefined || edit === undefined) throw new Error('Missing setNamedStyle')
  const current = jsonSchema(edit.input, 'input')
  expect(takesDifferently(old.input, current)).toEqual([])
  const fields = Schema.Struct({
    properties: Schema.Record(Schema.String, Schema.Unknown),
    required: Schema.Array(Schema.String),
  })
  const published = Schema.decodeUnknownSync(fields)(old.input),
    now = Schema.decodeUnknownSync(fields)(current)
  expect(now.required).toEqual(published.required)
  expect(now.properties['kind']).toEqual(published.properties['kind'])
  for (const field of ['name', 'basedOn', 'next', 'newName']) {
    expect(now.properties[field]).toEqual(published.properties[field])
    const accepts = (value: string | null) => Result.isSuccess(readAs(edit.input, { name: 'Body', [field]: value }))
    expect(accepts('')).toBe(false)
    expect(accepts('X'.repeat(200))).toBe(true)
    expect(accepts('X'.repeat(201))).toBe(false)
    expect(accepts(null)).toBe(field === 'basedOn' || field === 'next')
  }
})

it('W01 refuses each blank name without changing the file, revision or prior undo and redo [cap:CMD-DOCUMENT-SET-NAMED-STYLE]', () => {
  const file = documents.create('Agenda', host)
  done(
    file.edit([
      { edit: 'setNamedStyle', name: 'Body', kind },
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Plan', named: 'Body' }] },
    ]),
  )
  done(file.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Later' }]))
  const later = done(file.save())
  done(file.undo())
  const before = done(file.save()),
    revision = file.revision
  const blank = ' \t\u00a0\u2003'
  const fields = ['name', 'basedOn', 'next', 'newName']
  for (const keys of [...fields.map((field) => [field]), fields]) {
    const changes = Object.fromEntries(keys.map((field) => [field, blank]))
    const refused = file.edit([
      { edit: 'setText', at: 'paragraph 1', text: 'Discard' },
      { edit: 'setNamedStyle', name: 'Body', kind, ...changes },
    ])
    expect(refused).toMatchObject({
      refused: 'invalid',
      message: keys.map((field) => field + ': A style name cannot be blank').join('. '),
    })
    expect(file.revision).toBe(revision)
    expect(done(file.save())).toEqual(before)
  }
  done(file.redo())
  expect(done(file.save())).toEqual(later)
  done(file.undo())
  expect(done(file.save())).toEqual(before)
})

it('W01 resolves padded names and clears parent and following style links in saved Word styles [cap:CMD-DOCUMENT-SET-NAMED-STYLE]', () => {
  const file = documents.create('Headings', host)
  done(
    file.edit([
      { edit: 'setNamedStyle', name: '  Summary ', kind },
      { edit: 'setNamedStyle', name: ' Intro ', kind, basedOn: ' Summary', next: 'Summary ' },
    ]),
  )
  const styles = () => {
    const reopened = done(documents.open(done(file.save()), host))
    const pack = OfficePackage.open(done(reopened.exportOffice()).bytes)
    const all = childrenOf(pack.xml('word/styles.xml'), 'w:style')
    return (name: string) => all.find((one) => child(one, 'w:name')?.attributes['w:val'] === name)
  }
  const linked = styles(),
    parent = linked('Summary')?.attributes['w:styleId']
  expect(parent).toBeDefined()
  for (const key of ['w:basedOn', 'w:next']) expect(child(linked('Intro'), key)?.attributes['w:val']).toBe(parent)
  done(file.edit([{ edit: 'setNamedStyle', name: ' Intro', kind, newName: '  Overview ', basedOn: null, next: null }]))
  const cleared = styles()
  expect(cleared('Intro')).toBeUndefined()
  expect(cleared('Overview')).toBeDefined()
  for (const key of ['w:basedOn', 'w:next']) expect(child(cleared('Overview'), key)).toBeUndefined()
})
