import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { doc, documentPages, read, readDocument, writeDocument, type DocReader } from '@office/doc'
import { loadFonts } from '@office/draw'
import { everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { contextFrom, did, openedFrom, settling } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const edit = 'updateWordFields'
const run = (text: string) => '<w:r><w:t xml:space="preserve">' + text + '</w:t></w:r>'
const paragraph = (content: string) => '<w:p>' + content + '</w:p>'
const simple = (code: string, answer: string, locked = false) =>
  '<w:fldSimple w:instr="' +
  code.replaceAll('"', '&quot;') +
  '"' +
  (locked ? ' w:fldLock="true"' : '') +
  '>' +
  run(answer) +
  '</w:fldSimple>'
const instruction = (text: string) => '<w:r><w:instrText xml:space="preserve">' + text + '</w:instrText></w:r>'
const mark = (kind: string) => '<w:r><w:fldChar w:fldCharType="' + kind + '"/></w:r>'
const field = (code: string, answer: string) => mark('begin') + code + mark('separate') + run(answer) + mark('end')
const sample = (body: string) => openedFrom(doc.save(readDocument(documentWith(body), 'Fields').doc))
const source = paragraph('<w:bookmarkStart w:id="1" w:name="Fiscal"/>' + run('12') + '<w:bookmarkEnd w:id="1"/>')
function native(bytes: Uint8Array) {
  const xml = OfficePackage.open(bytes).xml('word/document.xml')
  if (xml === undefined) throw Error('Missing Word body')
  const nodes = [...everyElement(xml)]
  return {
    answers: nodes.filter((e) => e.name === 'w:t').map((e) => textOf(e)),
    codes: nodes.flatMap((e) => (e.name === 'w:instrText' ? [textOf(e).trim()] : (e.attributes['w:instr'] ?? []))),
  }
}
function inspection(file: DocReader, role: 'editor' | 'viewer' | 'commenter' = 'editor') {
  const result = read(file, { role, what: 'object', place: undefined, after: undefined, limit: 100 })
  if (isRefusal(result)) throw Error(result.message)
  return result.objects
}
it('W09 refreshes clock fields only in scope without touching locked or unfamiliar results [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', () => {
  const file = sample(
    paragraph(
      run('On ') +
        simple('DATE \\@ "d MMMM yyyy"', 'past') +
        simple('TIME \\@ "HH:mm:ss"', 'then') +
        simple('DATE', 'frozen', true) +
        simple('DATE \\@ "bad"', 'other') +
        simple('MERGEFIELD InternalOnly', 'kept'),
    ) + paragraph(simple('DATE', 'old')),
  )
  const context = contextFrom('d'),
    before = file.save()
  const refreshed = file.request([{ edit, at: 'paragraph 1', instructions: ['DATE', 'TIME'] }], context, settling)
  expect(refreshed).not.toHaveProperty('refusal')
  if ('refusal' in refreshed) throw Error(refreshed.refusal.message)
  const after = file.save()
  const original = native(writeDocument(doc.open(before)).bytes)
  const bytes = writeDocument(file.reader).bytes
  expect(native(bytes)).toEqual({
    answers: ['On ', '18 December 2026', '10:00:00', 'frozen', 'other', 'kept', 'old'],
    codes: original.codes,
  })
  expect(native(writeDocument(readDocument(bytes, 'Again').doc).bytes)).toEqual(native(bytes))
  expect(inspection(file.reader)?.[0]).toMatchObject({
    wordFields: [
      { state: 'time-dependent' },
      { state: 'time-dependent' },
      { state: 'locked' },
      { state: 'unsupported' },
      { state: 'unsupported', code: 'MERGEFIELD InternalOnly', cached: 'kept' },
    ],
  })
  for (const role of ['viewer', 'commenter'] as const)
    expect(inspection(file.reader, role)?.[0]).not.toHaveProperty('wordFields')
  file.takeBack(refreshed)
  expect(file.save()).toEqual(before)
  file.replay(refreshed)
  expect(file.save()).toEqual(after)
})
it('W09 reports stale references and sequences and resolves nested and literal IF operands [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', () => {
  const condition =
    instruction(' IF ') + field(instruction(' REF Fiscal '), '9') + instruction(' &gt; 10 "high" "low" ')
  const file = sample(
    source +
      paragraph(simple('REF Fiscal', '9') + simple('SEQ Figure \\r 4', '1') + simple('SEQ Figure', '2')) +
      paragraph(field(condition, 'low') + simple('IF "north" = "south" "a" "b"', 'a')),
  )
  expect(inspection(file.reader)?.[1]).toMatchObject({
    wordFields: [{ state: 'stale', cached: '9' }, { state: 'stale' }, { state: 'stale' }],
  })
  const before = native(writeDocument(file.reader).bytes)
  did(file, [{ edit, updatePolicy: 'requireAll' }], contextFrom('r'))
  expect(native(writeDocument(file.reader).bytes)).toEqual({
    answers: ['12', '12', '4', '5', '12', 'high', 'b'],
    codes: before.codes,
  })
  expect(inspection(file.reader)?.[1]).toMatchObject({
    wordFields: [{ state: 'current' }, { state: 'current' }, { state: 'current' }],
  })
})
it('W09 refuses strict updates atomically and preserves nested unknowns, results and switches [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', () => {
  const unknown = instruction(' IF ') + field(instruction(' SOMETHING Hidden '), '5') + instruction(' = 5 "new" "no" ')
  const file = sample(
    paragraph(
      simple('DATE', 'was') +
        field(unknown, 'old') +
        simple('SEQ Figure \\x', 'saved') +
        simple('TIME', 'locked', true),
    ),
  )
  const before = file.save(),
    context = contextFrom('x')
  expect(file.request([{ edit, updatePolicy: 'requireAll' }], context, settling)).toMatchObject({
    refusal: { refused: 'invalid' },
  })
  expect(file.save()).toEqual(before)
  const changed = file.request([{ edit }], context, settling)
  expect(changed).not.toHaveProperty('refusal')
  expect(native(writeDocument(file.reader).bytes)).toEqual({
    answers: ['12/18/2026', '5', 'old', 'saved', 'locked'],
    codes: native(writeDocument(doc.open(before)).bytes).codes,
  })
})
it('W06 W09 updates page counters at pagination and rebuilds a stale standalone contents field [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', async () => {
  const file = sample(
    paragraph(field(instruction(' TOC \\o "1-3" \\h \\z \\u '), 'Before')) +
      paragraph('<w:pPr><w:outlineLvl w:val="0"/></w:pPr>' + run('Report')) +
      paragraph(
        simple('PAGE', '90') + simple('NUMPAGES', '91') + simple('SECTIONPAGES', '92') + simple('PAGE \\# "bad"', '93'),
      ),
  )
  const refreshed = file.request([{ edit }], contextFrom('p'), settling)
  expect(refreshed).not.toHaveProperty('refusal')
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const pages = documentPages(file.reader, fonts)
  const choice = {
    copy: 'full' as const,
    pageOf: pages.numberOf,
    countersAt: pages.countersAt,
    pageCount: () => pages.count,
  }
  const written = native(writeDocument(file.reader, choice).bytes)
  expect(written.answers).not.toContain('Before')
  expect(written.answers.filter((text) => text === 'Report')).toHaveLength(2)
  expect(written.answers.slice(-4)).toEqual(['1', '1', '1', '93'])
  expect(written.codes).toContain('PAGE \\# "bad"')
})
