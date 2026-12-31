import { doc, readDocument, saveSnapshot } from '@office/doc'
import * as documents from '@office/doc'
import { OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving, taking } from '@office/core'
import { contextFrom, did, openedFrom } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

type Merge = (
  template: Uint8Array,
  rows: readonly { readonly values: Readonly<Record<string, unknown>> }[],
  context: Pick<ReturnType<typeof contextFrom>, 'ids'>,
) => unknown
const Merges = giving({ recipientCopies: Schema.declare((value): value is Merge => typeof value === 'function') })
const Copies = Schema.Array(
  taking({
    row: Schema.Int,
    file: Schema.optional(Schema.instanceOf(Uint8Array)),
    refusal: Schema.optional(Schema.Struct({ refused: Schema.String, message: Schema.String })),
  }),
)
const merged = (template: Uint8Array, rows: Parameters<Merge>[1]) =>
  Schema.decodeUnknownSync(Merges)(documents).recipientCopies(template, rows, contextFrom('m'))
const blocks = ['Dear {{client}},', '{{note?}}', '{{#items}}', '{{name}}: {{price:number:0.00}}', '{{/items}}']
function template() {
  const file = openedFrom(doc.empty('Letter')),
    context = contextFrom('t')
  did(file, [{ edit: 'insertBlocks', where: 'end', blocks: blocks.map((paragraph) => ({ paragraph })) }], context)
  did(file, [{ edit: 'addComment', at: 'paragraph 1', text: 'Internal remark' }], context)
  did(file, [{ edit: 'buildingBlock', library: 'Private clause', blocks: ['paragraph 1'] }], context)
  return file
}
const ada = { client: 'Ada Alpha', note: 'Signed in May', items: [{ name: 'Desk', price: 1200 }] },
  ben = {
    client: 'Ben Beta',
    items: [
      { name: 'Lamp', price: 34.5 },
      { name: 'Chair', price: 80 },
    ],
  }
const texts = (file: Uint8Array | undefined): readonly string[] => {
  if (file === undefined) return []
  const read = readDocument(file, 'Again').doc
  return read.blocks.map((b) => (b.kind === 'paragraph' ? read.inline(b.element).text : b.kind))
}
const everything = (file: Uint8Array | undefined): string => {
  if (file === undefined) return ''
  const parts = OfficePackage.open(file)
  return parts.paths.map((path) => path + textOfBytes(parts.bytes(path) ?? new Uint8Array())).join('\n')
}

it('W01 makes one separate Word file for each recipient with nothing of the other or of the template people [cap:DO-55]', () => {
  expect(Object.keys(documents)).toContain('recipientCopies')
  const file = template(),
    start = file.save()
  const [one, two, ...more] = Schema.decodeUnknownSync(Copies)(merged(start, [{ values: ada }, { values: ben }]))
  expect(more).toEqual([])
  expect([one?.row, two?.row]).toEqual([1, 2])
  expect(texts(one?.file)).toEqual(['Dear Ada Alpha,', 'Signed in May', 'Desk: 1200.00'])
  expect(texts(two?.file)).toEqual(['Dear Ben Beta,', '', 'Lamp: 34.50', 'Chair: 80.00'])
  const adas = ['Ada Alpha', 'Signed in May', 'Desk'],
    bens = ['Ben Beta', 'Lamp', 'Chair'],
    shared = ['Internal remark', 'Private clause', 'One Person', '{{', 'glossary']
  for (const [bytes, own, others] of [
    [one?.file, adas, bens],
    [two?.file, bens, adas],
  ] as const) {
    const all = everything(bytes)
    expect(own.filter((word) => !all.includes(word))).toEqual([])
    expect([...others, ...shared].filter((word) => all.includes(word))).toEqual([])
  }
  expect(file.save()).toEqual(start)
  const again = Schema.decodeUnknownSync(Copies)(merged(start, [{ values: ada }, { values: ben }]))
  expect(again.map((copy) => texts(copy.file))).toEqual([texts(one?.file), texts(two?.file)])
})
it('W01 refuses a recipient with a missing or unknown value by place and still makes the others [cap:DO-55]', () => {
  expect(Object.keys(documents)).toContain('recipientCopies')
  const start = template().save()
  const copies = Schema.decodeUnknownSync(Copies)(
    merged(start, [
      { values: { client: 'Ada', note: null } },
      { values: { client: 'Ada', items: [], phone: '1' } },
      { values: { client: 'Cleo', note: null, items: [] } },
      { values: { client: null, items: [] } },
    ]),
  )
  expect(copies.map((copy) => copy.file !== undefined)).toEqual([false, false, true, false])
  const [first = '', second = '', third, fourth = ''] = copies.map((copy) => copy.refusal?.message)
  expect(first).toMatch(/items.*paragraph 3/)
  expect(second).toMatch(/phone/)
  expect(third).toBeUndefined()
  expect(fourth).toMatch(/client.*blank.*paragraph 1/)
  expect(texts(copies[2]?.file).filter((text) => text !== '')).toEqual(['Dear Cleo,'])
})
it('W01 refuses a filled template, no recipients and too many recipients [cap:DO-55]', () => {
  expect(Object.keys(documents)).toContain('recipientCopies')
  const file = template(),
    start = file.save()
  for (const rows of [[], Array.from({ length: 501 }, () => ({ values: ben }))])
    expect(merged(start, rows)).toMatchObject({ refused: 'invalid' })
  did(file, [{ edit: 'populate', values: { client: 'Ada Alpha' } }], contextFrom('f'))
  const held = Schema.decodeUnknownSync(Schema.Struct({ refused: Schema.Literal('invalid'), message: Schema.String }))(
    merged(file.save(), [{ values: ben }]),
  )
  expect(held.message).toMatch(/client/)
  expect(merged(doc.empty('Plain'), [{ values: {} }])).toMatchObject({ refused: 'invalid' })
})
it('W01 names the braces that no value can fill before it makes a recipient file [cap:DO-55]', () => {
  const withText = (paragraph: string): Uint8Array => {
    const file = openedFrom(doc.empty('Letter'))
    did(file, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph }] }], contextFrom('t'))
    return file.save()
  }
  const refused = (file: Uint8Array): string =>
    Schema.decodeUnknownSync(Schema.Struct({ refused: Schema.Literal('invalid'), message: Schema.String }))(
      merged(file, [{ values: { client: 'Ada' } }]),
    ).message
  const long = `{{${'a'.repeat(33)}}}`
  for (const braces of ['{{First Name}}', '{{ client }}', '{{client-id}}', '{{1st}}', long])
    expect(refused(withText(`Dear {{client}} ${braces}`))).toContain(`"${braces}"`)
  const boxed = documentWith(
    `<w:p><w:r><w:t>Dear {{client}}</w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1270000" cy="635000"/><wp:docPr id="5" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>For {{cl</w:t></w:r><w:r><w:t>ient}}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
  )
  expect(refused(saveSnapshot(readDocument(boxed, 'Box').doc))).toMatch(/"\{\{client\}\}".*text box.*paragraph 1/)
  const [copy] = Schema.decodeUnknownSync(Copies)(
    merged(withText('Dear {{client}} {a} {{}} }}{{'), [{ values: { client: 'Ada' } }]),
  )
  expect(texts(copy?.file)).toContain('Dear Ada {a} {{}} }}{{')
})
