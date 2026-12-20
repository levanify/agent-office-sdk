import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, type DocumentEdit } from '../public.ts'
import { copiedHtml } from './copy-html.ts'
import { ParagraphOrder } from './paragraph-order.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = 'paragraph 1'
const literal = '{\n\t"name":  "A\\"B",  \n\n  "count": -12.5e2,\n  "ok": true\n}'
const code = (language: 'json' | 'plain', theme: 'light' | 'dark', source = literal): DocumentEdit => ({ edit: 'setText', at, text: { language, theme, source } })
function draft() {
  const file = documents.create('Examples', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Before' }, { paragraph: 'After' }] }]))
  return file
}
type File = ReturnType<typeof draft>
const inspect = (file: File) => done(file.read({ what: 'object', place: at })).objects?.[0]
function colour(file: File, word: string) {
  const index = literal.indexOf(word)
  return inspect(file)?.runs?.find((r) => r.from <= index && index < r.to)?.colour
}

it('W01 preserves literal tabs, blank lines and an escaped quote across language and theme changes [cap:DO-10]', () => {
  const file = draft(), id = inspect(file)?.id, other = documents.open(done(file.save()), host), base = file.revision
  expect(file.editAt(base, [code('json', 'light', literal.replaceAll('\n', '\r\n'))])).toMatchObject({ kind: 'edit' })
  expect(inspect(file)).toMatchObject({ id, text: literal })
  expect(inspect(file)?.runs?.every((r) => r.font === 'Liberation Mono')).toBe(true)
  const key = colour(file, '"name"'), number = colour(file, '-12.5e2')
  expect(new Set([key, number, colour(file, 'true'), colour(file, 'A\\"B')]).size).toBe(4)
  expect(file.editAt(base, [code('plain', 'dark')])).toHaveProperty('refused', 'changed_since')
  done(file.edit([code('plain', 'dark')]))
  expect(colour(file, '"name"')).toBe(colour(file, 'true'))
  expect(colour(file, '"name"')).not.toBe(key)
  expect(inspect(file)).toMatchObject({ id, text: literal })
  done(file.undo())
  expect(colour(file, '"name"')).toBe(key)
  done(file.redo())
  expect(inspect(file)?.text).toBe(literal)
  expect(inspect(other)?.text).toBe('Before')
  expect(done(file.read({ place: 'paragraph 2' })).text?.[0]?.text).toBe('After')
})

it('W08 copies formatted source after DOCX import without dropping indentation or trailing spaces [cap:DO-10]', () => {
  const file = draft()
  done(file.edit([code('json', 'dark')]))
  const bytes = done(file.exportOffice()).bytes, body = child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body')
  const ps = childrenOf(body, 'w:p'), first = ps[0]
  if (first === undefined) throw new Error('Missing example')
  expect(ps).toHaveLength(2)
  const elements = [...everyElement(first)]
  expect(elements.filter((e) => e.name === 'w:tab')).toHaveLength(1)
  expect(elements.filter((e) => e.name === 'w:br')).toHaveLength(5)
  expect(elements.some((e) => e.name === 'w:t' && textOf(e).endsWith('  ') && e.attributes['xml:space'] === 'preserve')).toBe(true)
  const restored = done(documents.importOffice(bytes, 'Sample.docx', host))
  expect(inspect(restored)?.text).toBe(literal)
  expect(colour(restored, 'true')).toBe(colour(file, 'true'))
  const doc = openSnapshot(done(restored.save())), flow = new ParagraphOrder().body(doc), block = flow.ids[0] ?? ''
  const html = copiedHtml({ doc, lostIn: () => [] }, flow, { from: { block, at: 0 }, to: { block, at: literal.length } }, undefined)
  expect(html.replaceAll('<br>', '\n').replaceAll(/<[^>]+>/g, '').replaceAll('&quot;', '"')).toBe(literal)
})

it('W01 refuses malformed source and protects linked text without committing a partial change [cap:DO-10]', () => {
  const file = draft(), base = file.revision
  for (const source of ['a\uFFFCb', '\uD800', 'a\u0001b', 'true,'.repeat(2001)]) {
    expect(file.edit([{ edit: 'setText', at: 'paragraph 2', text: 'Changed' }, code('json', 'light', source)])).toHaveProperty('refused', 'invalid')
  }
  expect(file.revision).toBe(base)
  done(file.edit([{ edit: 'setHyperlink', at, to: 'https://example.org' }]))
  expect(file.edit([code('json', 'light')])).toHaveProperty('refused', 'invalid')
  expect(inspect(file)?.text).toBe('Before')
})
