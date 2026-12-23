import { isRefusal, LocalSession } from '@office/core'
import { expect, it } from 'vitest'
import { doc, documents } from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'

const rows = ['Name\tNote\t', '"West\tshop"\t"one', 'two ""quotes"""\t', '\t=2+3\t']
const toTable = {
  edit: 'addTable',
  convert: { direction: 'toTable', from: 'paragraph 2', through: 'paragraph 5', delimiter: 'tab' },
}
const toText = { edit: 'addTable', convert: { direction: 'toText', table: 'table 1', delimiter: 'tab' } }
function session() {
  return new LocalSession(doc, doc.empty('Delimited'), host)
}
function at(file: ReturnType<typeof documents.create>, place: string) {
  const object = done(file.read({ what: 'object', place })).objects?.[0]
  if (object === undefined) throw Error('Missing ' + place)
  return object
}
it('W03 converts a quoted tab range, preserves empty values through DOCX and restores adjacent paragraphs [cap:CMD-DOCUMENT-ADD-TABLE] [cap:DO-36]', () => {
  const file = session()
  done(
    file.applyBatch([
      { edit: 'insertBlocks', where: 'end', blocks: ['Before', ...rows, 'After'].map((paragraph) => ({ paragraph })) },
    ]),
  )
  const original = done(documents.open(done(file.save()), host))
  const first = at(original, 'paragraph 1'),
    last = at(original, 'paragraph 6')
  expect(isRefusal(file.applyBatch([toTable]))).toBe(false)
  const table = done(documents.open(done(file.save()), host))
  expect(at(table, 'paragraph 1').id).toBe(first.id)
  expect(at(table, 'paragraph 2').id).toBe(last.id)
  const copy = done(documents.importOffice(done(table.exportOffice()).bytes, 'Quoted.docx', host))
  expect(['A1', 'C1', 'A2', 'B2', 'C2', 'A3', 'B3', 'C3'].map((p) => at(copy, 'table 1 ' + p).text)).toEqual([
    'Name',
    '',
    'West\tshop',
    'one\ntwo "quotes"',
    '',
    '',
    '=2+3',
    '',
  ])
  expect(at(copy, 'table 1 B3')).not.toHaveProperty('documentCell.expression')
  const opened = new LocalSession(doc, done(copy.save()), host)
  done(opened.applyBatch([toText]))
  const restored = done(documents.open(done(opened.save()), host))
  expect([1, 2, 3, 4, 5, 6].map((i) => at(restored, 'paragraph ' + i).text)).toEqual(['Before', ...rows, 'After'])
  done(file.undo())
  const undo = done(documents.open(done(file.save()), host))
  expect(at(undo, 'paragraph 2')).toEqual(at(original, 'paragraph 2'))
  done(file.redo())
  expect(at(done(documents.open(done(file.save()), host)), 'table 1 A2').text).toBe('West\tshop')
})
it('W03 quotes comma output and rejects ragged and malformed ranges atomically [cap:DO-36]', () => {
  const file = session()
  done(
    file.applyBatch([
      {
        edit: 'addTable',
        where: 'end',
        content: [
          [' a ', 'North, West', ''],
          ['He said "ok"', '', ''],
        ],
      },
    ]),
  )
  expect(isRefusal(file.applyBatch([{ edit: 'addTable', convert: { ...toText.convert, delimiter: 'comma' } }]))).toBe(
    false,
  )
  const before = done(file.save())
  const text = done(documents.open(before, host))
  expect([1, 2].map((i) => at(text, 'paragraph ' + i).text)).toEqual([' a ,"North, West",', '"He said ""ok""",,'])
  for (const value of ['x,y', '"never closed,z,', '"closed"more,z,', 'a"b,c,', 'x,'.repeat(63)]) {
    expect(
      file.applyBatch([
        { edit: 'setText', at: 'paragraph 1', text: value },
        {
          edit: 'addTable',
          convert: { direction: 'toTable', from: 'paragraph 1', through: 'paragraph 2', delimiter: 'comma' },
        },
      ]),
    ).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(before)
  }
})
