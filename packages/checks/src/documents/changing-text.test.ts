import { readFile } from 'node:fs/promises'
import { OpenArtifact, type RawEdit } from '@office/core'
import { doc, documentPages, openSnapshot, readDocument, saveSnapshot, type Doc, type DocReader } from '@office/doc'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  flat = (all: readonly Instruction[]): readonly Instruction[] =>
    all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`,
  p = (...inside: readonly string[]): string => `<w:p>${inside.join('')}</w:p>`
const ann = (id: number, name = ''): string =>
  `w:id="${id}" w:author="Ann" w:date="2026-11-03T09:00:00Z"${name === '' ? '' : ` w:name="${name}"`}`
const inserted = (id: number, ...inside: readonly string[]): string => `<w:ins ${ann(id)}>${inside.join('')}</w:ins>`
const moved = (side: 'From' | 'To', id: number, name: string, text: string): string =>
  `<w:move${side}RangeStart ${ann(id, name)}/><w:move${side} ${ann(id + 1)}>${run(text)}</w:move${side}><w:move${side}RangeEnd w:id="${id}"/>`
const opened = (body: string): OpenDocument =>
  new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(readDocument(documentWith(body), 'Text').doc))
const request = contextFrom('q')
const does = (file: OpenDocument, ...edits: readonly RawEdit[]): ReturnType<typeof did> => did(file, edits, request)
const refusal = (file: OpenDocument, ...edits: readonly RawEdit[]): string => {
  const before = file.save(),
    done = file.request(edits, request, settling)
  expect(file.save()).toEqual(before)
  return 'refusal' in done ? done.refusal.message : 'it was done'
}
const texts = (file: OpenDocument): readonly string[] =>
  file.reader.blocks.map((b) => (b.kind === 'paragraph' ? file.reader.inline(b.element).text : b.kind))
const linked = (): OpenDocument => {
  const file = opened(p(run('Net debt USD')))
  does(
    file,
    { edit: 'linkTo', at: 'paragraph 1', part: { from: 9, to: 9 }, artifact: 'a_1', address: 'Model!C12' },
    { edit: 'setText', at: 'paragraph 1', part: { from: 13, to: 13 }, text: ' ' },
  )
  return file
}
const commented = (file: OpenDocument): readonly (string | undefined)[] =>
  file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))
const takenBack = (file: OpenDocument, ...edits: readonly RawEdit[]): void => {
  const before = file.save(),
    done = does(file, ...edits),
    after = file.save()
  file.takeBack(done)
  expect(file.save()).toEqual(before)
  file.replay(done)
  expect(file.save()).toEqual(after)
  expect(saveSnapshot(openSnapshot(after))).toEqual(after)
}

describe('edits that reach into a linked number', () => {
  it.each<readonly [string, RawEdit]>([
    ['replace it', { edit: 'setText', at: 'paragraph 1', part: { find: '48.2' }, text: '999' }],
    ['replace a part of it', { edit: 'setText', at: 'paragraph 1', part: { from: 10, to: 11 }, text: '9' }],
    ['write into it', { edit: 'setText', at: 'paragraph 1', part: { from: 11, to: 11 }, text: '7' }],
    [
      'replace words that begin before it',
      { edit: 'setText', at: 'paragraph 1', part: { from: 5, to: 10 }, text: 'x' },
    ],
    ['break it over two lines', { edit: 'setText', at: 'paragraph 1', part: { from: 11, to: 11 }, text: '\n' }],
    ['find and replace in it', { edit: 'replaceText', find: '8', replacement: '9' }],
    [
      'put another kind of text into it',
      {
        edit: 'setText',
        at: 'paragraph 1',
        part: { from: 11, to: 11 },
        text: [{ text: 'bold', style: { bold: true } }],
      },
    ],
  ])('L01 only %s when the link may go, and the number is plain text after that', (_what, edit) => {
    const file = linked()
    expect(texts(file)).toEqual(['Net debt 48.2 USD'])
    expect(refusal(file, edit)).toContain('linksMayGo')
    takenBack(file, { ...edit, linksMayGo: true })
    expect(file.reader.margin.links).toEqual([])
    expect(JSON.stringify(file.reader.blocks[0]?.element)).not.toContain('office:l_')
  })
  it('L01 keeps the rest of a number that loses its link', () => {
    const file = linked()
    does(file, { edit: 'replaceText', find: '8', replacement: '9', linksMayGo: true })
    expect(texts(file)).toEqual(['Net debt 49.2 USD'])
  })
  it('L01 does not split a linked number over two paragraphs', () => {
    const file = linked()
    expect(refusal(file, { edit: 'splitParagraph', at: 'paragraph 1', offset: 11 })).toContain('linked number')
    does(file, { edit: 'splitParagraph', at: 'paragraph 1', offset: 9 }, { edit: 'updateLinks', links: 'all' })
    expect(texts(file)).toEqual(['Net debt ', '48.2 USD'])
  })
  it.each<readonly [string, RawEdit]>([
    ['a style', { edit: 'setTextStyle', at: 'paragraph 1', part: { from: 10, to: 11 }, style: { bold: true } }],
    [
      'a link to a web page',
      { edit: 'setHyperlink', at: 'paragraph 1', part: { from: 7, to: 11 }, to: 'https://example.com/' },
    ],
    ['a footnote', { edit: 'addFootnote', at: 'paragraph 1', offset: 11, text: 'Note' }],
    [
      'another linked number',
      { edit: 'linkTo', at: 'paragraph 1', part: { from: 10, to: 11 }, artifact: 'a_1', address: 'Model!C13' },
    ],
  ])('L01 treats the number as a whole for %s', (_what, edit) => {
    const file = linked()
    takenBack(file, edit)
    expect(texts(file)[0]?.replaceAll('\uFFFC', '')).toBe('Net debt 48.2 USD')
    expect(file.reader.margin.links).toHaveLength(1)
    const before = texts(file)
    does(file, { edit: 'updateLinks', links: 'all' })
    expect(texts(file)).toEqual(before)
  })
})

describe('ending a link', () => {
  const ending = (state: 'current' | 'changed' | 'gone' | 'not_checked_yet', value = true): OpenDocument => {
    const reader = openSnapshot(linked().save()),
      [link] = reader.margin.links
    if (link === undefined) throw new Error('No link')
    reader.margin.putLink(link.id, { ...link, state, ...(value ? {} : { value: null }) })
    return new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(reader))
  }
  it('L01 F11 refuses to make a missing number look typed, also when somebody confirms it', () => {
    for (const file of [ending('gone'), ending('current', false)])
      for (const more of [{}, { oldIsFine: true }]) {
        const done = file.request(
          [{ edit: 'removeLink', at: file.reader.margin.links[0]?.id ?? '', ...more }],
          request,
          settling,
        )
        expect('refusal' in done ? done.refusal.refused : 'it was done').toBe('missing_number')
        expect(file.reader.margin.links).toHaveLength(1)
      }
  })
  it('L01 F11 asks a person about a number that is out of date, and says where it came from after that', () => {
    const file = ending('changed'),
      done = file.request([{ edit: 'removeLink', at: file.reader.margin.links[0]?.id ?? '' }], request, settling)
    expect('refusal' in done ? done.refusal.refused : 'it was done').toBe('unconfirmed')
    takenBack(file, { edit: 'removeLink', at: 'paragraph 1', oldIsFine: true })
    expect([file.reader.margin.links.length, file.reader.margin.sources.map((s) => s.note)]).toEqual([
      0,
      ['Typed from an unconfirmed result'],
    ])
  })
  it('L01 ends the link of a number that is up to date', () => {
    const file = linked()
    does(file, { edit: 'removeLink', at: 'paragraph 1' })
    expect([texts(file), file.reader.margin.links, file.reader.margin.sources]).toEqual([['Net debt 48.2 USD'], [], []])
  })
})

describe('words that an address names', () => {
  const price = (): OpenDocument => opened(p(run('The price is 25 dollars')))
  it.each<readonly [string, RawEdit, readonly string[]]>([
    ['writes over them', { edit: 'setText', at: 'paragraph 1 "25"', text: '80' }, ['The price is 80 dollars']],
    [
      'puts a linked number in their place',
      { edit: 'linkTo', at: 'paragraph 1 "25"', artifact: 'a_1', address: 'Model!C12' },
      ['The price is 48.2 dollars'],
    ],
    [
      'puts a footnote behind them',
      { edit: 'addFootnote', at: 'paragraph 1 "25"', text: 'Note' },
      ['The price is 25\uFFFC dollars'],
    ],
    ['splits before them', { edit: 'splitParagraph', at: 'paragraph 1 "25"' }, ['The price is ', '25 dollars']],
  ])('W01 %s and over nothing else', (_what, edit, after) => {
    const file = price()
    does(file, edit)
    expect(texts(file)).toEqual(after)
  })
  it('W01 refuses to write over words that have moved since somebody read them', () => {
    const file = price(),
      at = file.reader.anchorFor('paragraph 1 "25"') ?? ''
    does(file, { edit: 'setText', at: 'paragraph 1', part: { from: 0, to: 0 }, text: 'Today: ' })
    expect(refusal(file, { edit: 'setText', at, text: '80' })).toContain('changed since')
  })
  it('W01 finds words without regard to case where capital letters are longer than small ones', () => {
    const file = opened(p(run('İ TAX 123')))
    does(file, { edit: 'replaceText', find: 'tax', replacement: 'VAT', matchCase: false })
    expect(texts(file)).toEqual(['İ VAT 123'])
  })
})

describe('tracked changes of somebody else', () => {
  it('W07 accepts one move, and leaves another one that was made in the same minute', () => {
    const file = opened(
      [
        p(moved('From', 1, 'First', 'One')),
        p(moved('From', 3, 'Second', 'Two')),
        p(moved('To', 5, 'First', 'One')),
        p(moved('To', 7, 'Second', 'Two')),
      ].join(''),
    )
    expect(does(file, { edit: 'reviewChanges', changes: ['change 1'], accept: true }).edits).toHaveLength(1)
    const left = JSON.stringify(file.reader.body.container)
    expect([left.match(/"w:move(From|To)"/g)?.length, left.includes('First'), left.match(/Second/g)?.length]).toEqual([
      2,
      false,
      2,
    ])
    does(file, { edit: 'reviewChanges', changes: 'all', accept: false })
    expect(texts(file)).toEqual(['', 'Two', 'One', ''])
  })
  const reviewed: readonly (readonly [string, string, RawEdit, string, string])[] = [
    [
      'over an insertion',
      p(run('Rate '), inserted(1, run('10')), run('%')),
      { edit: 'setText', at: 'paragraph 1', part: { find: '10' }, text: '25' },
      'Rate 25%',
      'Rate 25%',
    ],
    [
      'inside an insertion',
      p(run('Rate '), inserted(1, run('10')), run('%')),
      { edit: 'setText', at: 'paragraph 1', part: { from: 6, to: 6 }, text: '.' },
      'Rate 1.0%',
      'Rate .%',
    ],
    [
      'inside a link that was inserted',
      p(run('See '), inserted(1, `<w:hyperlink w:anchor="here">${run('page')}</w:hyperlink>`)),
      { edit: 'setText', at: 'paragraph 1', part: { from: 6, to: 6 }, text: '-' },
      'See pa-ge',
      'See -',
    ],
    [
      'inside words that were moved here',
      p(run('So '), moved('To', 1, 'm', 'moved')),
      { edit: 'setText', at: 'paragraph 1', part: { from: 5, to: 6 }, text: 'W' },
      'So moWed',
      'So W',
    ],
    [
      'as runs with a style',
      p(run('Rate '), inserted(1, run('10')), run('%')),
      { edit: 'setText', at: 'paragraph 1', part: { find: '10' }, text: [{ text: '25', style: { bold: true } }] },
      'Rate 25%',
      'Rate 25%',
    ],
  ]
  it.each(reviewed)(
    'W07 keeps text that is written %s when the change is rejected, and when it is accepted',
    (_where, body, edit, accepted, rejected) => {
      for (const [accept, after] of [
        [true, accepted],
        [false, rejected],
      ] as const) {
        const file = opened(body + p(run('Last')))
        takenBack(file, edit)
        expect(texts(file)[0]).toBe(accepted)
        if (JSON.stringify(file.reader.body.container).includes('w:author'))
          does(file, { edit: 'reviewChanges', changes: 'all', accept })
        expect(texts(file)[0]).toBe(after)
      }
    },
  )
  it('W07 puts a footnote into an insertion without giving it to the one who inserted the words', () => {
    const file = opened(p(run('Rate '), inserted(1, run('10%'))) + p(run('Last')))
    does(
      file,
      { edit: 'addFootnote', at: 'paragraph 1', offset: 7, text: 'Note' },
      { edit: 'reviewChanges', changes: 'all', accept: false },
    )
    expect(texts(file)[0]).toBe('Rate \uFFFC')
  })
})

describe('comments beside words', () => {
  const beside = (body: string, at: string): OpenDocument => {
    const file = opened(body)
    does(file, { edit: 'addComment', at, text: 'Check this' })
    return file
  }
  it('W01 W07 keeps a comment at its words when two paragraphs become one, and when that is undone', () => {
    for (const at of ['paragraph 2 "Beta"', 'paragraph 2']) {
      const file = beside(p(run('Alpha ')) + p(run('Beta')), at)
      takenBack(file, { edit: 'joinParagraphs', first: 'paragraph 1' })
      expect(commented(file)).toEqual(['paragraph 1 "Beta"'])
    }
  })
  it('W01 W07 keeps a comment at its words when a paragraph becomes two', () => {
    const file = beside(p(run('Net debt 48.2')), 'paragraph 1 "48.2"')
    takenBack(file, { edit: 'splitParagraph', at: 'paragraph 1', offset: 9 })
    expect(commented(file)).toEqual(['paragraph 2 "48.2"'])
    does(
      file,
      { edit: 'setText', at: 'paragraph 2', part: { from: 4, to: 4 }, text: ' million' },
      { edit: 'setText', at: 'paragraph 2', part: { from: 2, to: 2 }, text: '\n' },
    )
    expect(commented(file)).toEqual(['paragraph 2 "48"'])
  })
  it.each<readonly [string, RawEdit, string | undefined]>([
    [
      'text comes before them',
      { edit: 'setText', at: 'paragraph 1', part: { from: 0, to: 0 }, text: 'Our ' },
      'paragraph 1 "48.2"',
    ],
    [
      'text comes behind them',
      { edit: 'setText', at: 'paragraph 1', text: 'x', part: { find: 'million' } },
      'paragraph 1 "48.2"',
    ],
    ['they are written again', { edit: 'setText', at: 'paragraph 1 "48.2"', text: '50.1' }, 'paragraph 1 "50.1"'],
    ['words are replaced on both sides', { edit: 'replaceText', find: 'n', replacement: 'nn' }, 'paragraph 1 "48.2"'],
    ['they are deleted', { edit: 'setText', at: 'paragraph 1 "48.2"', text: '' }, undefined],
    [
      'lines break on both sides',
      { edit: 'setText', at: 'paragraph 1', part: { from: 3, to: 4 }, text: '\n' },
      'paragraph 2 "48.2"',
    ],
  ])('W01 W07 keeps a comment at its words when %s, and when that is undone', (_what, edit, after) => {
    const file = beside(p(run('Net debt 48.2 million')), 'paragraph 1 "48.2"')
    takenBack(file, edit)
    expect(commented(file)).toEqual([after])
  })
  it('W07 keeps a comment that was written after two paragraphs became one, when that is undone', () => {
    const file = opened(p(run('Alpha ')) + p(run('Beta'))),
      done = does(file, { edit: 'joinParagraphs', first: 'paragraph 1' })
    does(file, { edit: 'addComment', at: 'paragraph 1 "Beta"', text: 'Check this' })
    file.takeBack(done)
    expect([texts(file), commented(file)]).toEqual([['Alpha ', 'Beta'], ['paragraph 2 "Beta"']])
  })
  it('W07 keeps a comment on words when the number of a caption before them changes', () => {
    const caption = (n: number): string =>
      p(run('Figure '), `<w:fldSimple w:instr=" SEQ Figure ">${run(String(n))}</w:fldSimple>`, run(' Net debt'))
    const file = beside(
      Array.from({ length: 9 }, (_, i) => caption(i + 1)).join('') + caption(10),
      'paragraph 10 "Net debt"',
    )
    takenBack(file, { edit: 'deleteBlocks', blocks: ['paragraph 1'] })
    expect([texts(file)[8], commented(file)]).toEqual(['Figure 9 Net debt', ['paragraph 9 "Net debt"']])
  })
})

describe('fields', () => {
  let fonts: FontBook
  beforeAll(async () => {
    fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  })
  const drawn = ({ reader }: OpenDocument): string =>
    flat(documentPages(reader, fonts).page(0)?.instructions ?? [])
      .flatMap((x) => (x.kind === 'glyphs' ? [x.text] : []))
      .join('')
  const simple = `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`,
    mark = (kind: string): string => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`,
    complex = `${mark('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${mark('separate')}${run('12')}${mark('end')}`
  it.each<readonly [string, string, RawEdit, string]>([
    [
      'a whole page number',
      simple,
      { edit: 'setText', at: 'paragraph 1', part: { find: '1' }, text: '900' },
      'Net debt 900',
    ],
    [
      'a part of a page number',
      complex,
      { edit: 'setText', at: 'paragraph 1', part: { from: 9, to: 10 }, text: '9' },
      'Net debt 92',
    ],
  ])('W01 draws what somebody writes over %s', (_what, field, edit, after) => {
    const file = opened(p(run('Net debt '), field))
    takenBack(file, edit)
    expect([texts(file)[0], drawn(file)]).toEqual([after, after])
  })
  it('P11 V11 leads nobody from a drawing to a file, a script or a share', () => {
    const led = ({ reader }: OpenDocument): readonly string[] =>
      flat(documentPages(reader, fonts).page(0)?.instructions ?? []).flatMap((i) => (i.kind === 'link' ? [i.to] : []))
    for (const to of [
      'https://example.com/fine',
      'file:///etc/passwd',
      'javascript:alert(1)',
      '\\\\server\\share',
      'ms-word:ofe|u|https://example.com',
    ]) {
      const file = opened(p(run('Read '), run('this')))
      does(file, { edit: 'setHyperlink', at: 'paragraph 1 "this"', to: 'https://example.com/first' })
      const reader = openSnapshot(file.save()),
        relation = reader.part(reader.main)?.relations.find((r) => r.target === 'https://example.com/first')
      if (relation === undefined) throw new Error('No link')
      reader.relate(reader.main, relation.id, { ...relation, target: to })
      expect(led(new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(reader)))).toEqual(
        to.startsWith('https:') ? [to] : [],
      )
    }
  })
})
