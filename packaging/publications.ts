import { deepStrictEqual, ok } from 'node:assert/strict'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'

function value<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}

const host = { context: shelfContext }
const doc = documents.create('Brief', host)
value(doc.edit([
  { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'East sold 20' }] },
  { edit: 'setText', at: 'paragraph 1', part: { find: '20' }, tracked: true, text: '24' },
]))
const imported = value(documents.importOffice(value(doc.exportOffice()).bytes, 'Brief.docx', host))
deepStrictEqual(value(imported.read()).text?.map((t) => t.text), ['East sold 24'])
value(imported.edit([{ edit: 'reviewChanges', changes: 'all', accept: false }]))
deepStrictEqual(value(imported.read()).text?.map((t) => t.text), ['East sold 20'])
const deck = decks.create('Results', host)
value(deck.edit([{ edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Regional sales' }]))
const copy = value(decks.importOffice(value(deck.exportOffice()).bytes, 'Results.pptx', host))
ok(JSON.stringify(value(copy.read())).includes('Regional sales'))
value(deck.undo())
value(deck.redo())
deepStrictEqual(value(deck.read()), value(decks.open(value(deck.save()), host).read()))
for (const file of [doc, imported, deck, copy]) file.dispose()
