import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documentPages, documents, openSnapshot } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = 'paragraph 1'
function paragraphs() {
  const file = documents.create('Indent', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First\vNext', style: { indent: 30, firstLine: 12, align: 'left' } }, { paragraph: 'Last' }] },
    { edit: 'setSection', section: 'all', paper: { width: 240, height: 240 }, margins: { top: 20, bottom: 20, left: 20, right: 20 } },
  ]))
  return file
}
const origins = (file: ReturnType<typeof paragraphs>) => documentPages(openSnapshot(done(file.save())), fonts).linesOn(0).map((line) => line.x)
it('W01 sets a hanging indent while clearing first-line spacing in the same request [cap:DO-03]', () => {
  const file = paragraphs(), before = origins(file), other = documents.open(done(file.save()), host)
  expect(before).toEqual([62, 50, 20])
  const base = file.revision
  done(file.editAt(base, [{ edit: 'setParagraphStyle', at, style: { firstLine: null, hanging: 15 } }]))
  expect(origins(file)).toEqual([35, 50, 20])
  expect(file.editAt(base, [{ edit: 'setParagraphStyle', at, style: { indent: 90 } }])).toHaveProperty('refused', 'changed_since')
  const bytes = done(file.exportOffice()).bytes, body = child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body')
  const properties = child(childrenOf(body, 'w:p')[0], 'w:pPr')
  expect(child(properties, 'w:ind')?.attributes).toEqual({ 'w:left': '600', 'w:hanging': '300' })
  expect(child(properties, 'w:jc')?.attributes['w:val']).toBe('left')
  expect(origins(done(documents.importOffice(bytes, 'Indent.docx', host)))).toEqual([35, 50, 20])
  done(file.undo())
  expect(origins(file)).toEqual(before)
  done(file.redo())
  expect(origins(file)).toEqual([35, 50, 20])
  expect(origins(other)).toEqual(before)
})
it('W01 clears only the named indent while keeping the opposite indent and the next paragraph [cap:DO-03]', () => {
  const file = paragraphs()
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { hanging: null } }]))
  expect(origins(file)).toEqual([62, 50, 20])
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { hanging: 10 } }, { edit: 'setParagraphStyle', at, style: { firstLine: null } }]))
  expect(origins(file)).toEqual([40, 50, 20])
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { hanging: null, firstLine: 8 } }]))
  expect(origins(file)).toEqual([58, 50, 20])
  done(file.edit([{ edit: 'setParagraphStyle', at, style: { firstLine: 0 } }]))
  expect(origins(file)).toEqual([50, 50, 20])
})
it('W01 refuses invalid indent batches before publishing a new line origin [cap:DO-03]', () => {
  const file = paragraphs(), before = origins(file)
  for (const style of [{ hanging: -1 }, { firstLine: 1585 }]) {
    expect(file.edit([{ edit: 'setParagraphStyle', at, style: { indent: 4 } }, { edit: 'setParagraphStyle', at, style }])).toHaveProperty('refused', 'invalid')
  }
  expect(file.edit([{ edit: 'setParagraphStyle', at: 'paragraph 99', style: { indent: 4 } }])).toHaveProperty('refused')
  expect(origins(file)).toEqual(before)
})
