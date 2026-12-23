import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { documents, type DocumentEdit } from '@office/doc'
import { loadFonts, shelfContext, type Instruction } from '@office/draw'
import {
  bytesOfText,
  child,
  elementsOf,
  everyElement,
  OfficePackage,
  packFiles,
  readXml,
  textOf,
  textOfBytes,
  unpackFiles,
  type Element,
} from '@office/ooxml'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { odtFixture } from './odt-fixture.ts'

const host = { context: shelfContext }
const fonts = await loadFonts((name) => readFile(new URL(name, fontFolder)))
type Session = ReturnType<typeof documents.create>
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const all = (root: Element | undefined, name: string) =>
  root === undefined ? [] : [...everyElement(root)].filter((e) => e.name === name)
const inside = (e: Element | undefined): readonly Element[] => (e === undefined ? [] : elementsOf(e))
const opened = (bytes: Uint8Array, name = 'Launch.odt') => value(documents.importOffice(bytes, name, host))
const odt = (session: Session) => {
  const { bytes, notes } = value(session.exportAs('odt')),
    files = unpackFiles(bytes)
  const part = (path: string) => readXml(textOfBytes(files.get(path) ?? bytesOfText('<missing/>')))
  return {
    bytes,
    notes: notes.join('\n'),
    content: part('content.xml'),
    styles: part('styles.xml'),
    meta: part('meta.xml'),
  }
}
function changedOdt(change: (path: string, text: string) => string, more: readonly (readonly [string, string])[] = []) {
  const files = [...unpackFiles(odtFixture())].map(([path, bytes]) => ({
    path,
    bytes: path.endsWith('.png') ? bytes : bytesOfText(change(path, textOfBytes(bytes))),
    squeeze: path !== 'mimetype',
  }))
  return packFiles([...files, ...more.map(([path, text]) => ({ path, bytes: bytesOfText(text), squeeze: true }))])
}
function changedWord(session: Session, change: (text: string) => string): Session {
  const pack = OfficePackage.open(value(session.exportOffice()).bytes)
  pack.setBytes('word/document.xml', bytesOfText(change(pack.text('word/document.xml') ?? '')))
  return opened(pack.save(), 'Launch.docx')
}
const styleOf = (root: Element, name: string | undefined) =>
  all(root, 'style:style').find((e) => e.attributes['style:name'] === name && e.attributes['style:family'] === 'text')
const lookOf = (style: Element | undefined) => child(style, 'style:text-properties')?.attributes ?? {}
const words = (items: readonly Instruction[]): string =>
  items.map((i): string => ('inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '')).join('')
function running(session: Session) {
  const pages = value(session.pages(fonts))
  return Array.from({ length: pages.count }, (_, i) =>
    (words(pages.page(i)?.instructions ?? []).match(/(?:Odd|Even|First)(?:Foot|Head)/g) ?? []).sort((a, b) =>
      a.localeCompare(b),
    ),
  )
}
const edge = (kind: 'header' | 'footer', pages: 'all' | 'first' | 'even', text: string): DocumentEdit => ({
  edit: 'setHeaderFooter',
  section: 'all',
  kind,
  pages,
  content: [{ paragraph: text }],
})
function report(edges: readonly DocumentEdit[]): Session {
  const session = documents.create('Report', host)
  const blocks = ['A', 'B', 'C'].map((paragraph) => ({ paragraph, style: { startOnNewPage: true } }))
  value(session.edit([{ edit: 'insertBlocks', where: 'end', blocks }, ...edges]))
  return session
}

it('F02 keeps the name of a character style through ODT and writes only what the text changes [cap:DO-70]', () => {
  const session = opened(
    odtFixture({
      body: '<x:p>Be <x:span x:style-name="Strong">firm</x:span> and <x:span x:style-name="Strong">kind</x:span> now</x:p><x:h x:style-name="Heading_20_1" x:outline-level="1">Loud words</x:h><x:h x:style-name="Heading_20_1" x:outline-level="1"><x:span x:style-name="Strong">Bold title</x:span></x:h>',
    }),
  )
  try {
    value(
      session.edit([{ edit: 'setTextStyle', at: 'paragraph 1', part: { find: 'kind' }, style: { colour: '#aa3300' } }]),
    )
    const word = changedWord(session, (text) =>
      text.replace(/<w:t[^>]*>Loud words<\/w:t>/, '<w:rPr><w:rStyle w:val="Strong"/></w:rPr>$&'),
    )
    try {
      const { content, styles } = odt(word)
      const span = (text: string) =>
        all(content, 'text:span').find((e) => textOf(e) === text)?.attributes['text:style-name']
      expect(span('firm')).toBe('Strong')
      const named = styleOf(styles, 'Strong')
      expect(named?.attributes['style:parent-style-name']).toBeUndefined()
      expect(lookOf(named)).toEqual({
        'fo:font-weight': 'bold',
        'style:font-weight-asian': 'bold',
        'style:font-weight-complex': 'bold',
      })
      const kind = styleOf(content, span('kind'))
      expect(kind?.attributes['style:parent-style-name']).toBe('Strong')
      expect(lookOf(kind)).toMatchObject({ 'fo:color': '#AA3300' })
      expect(lookOf(kind)).not.toHaveProperty('fo:font-weight')
      const loud = styleOf(content, span('Loud words'))
      expect(loud?.attributes['style:parent-style-name']).toBe('Strong')
      expect(lookOf(loud)).toMatchObject({ 'fo:font-weight': 'normal' })
      expect(span('Bold title')).toBe('Strong')
      const again = opened(odt(word).bytes)
      try {
        const document = OfficePackage.open(value(again.exportOffice()).bytes).xml('word/document.xml')
        const runs = all(document, 'w:r').map((r) => [textOf(r), all(r, 'w:rStyle')[0]?.attributes['w:val']])
        const weights = all(document, 'w:r').map((r) => [textOf(r), all(r, 'w:b').map((e) => e.attributes['w:val'])])
        expect(weights).toEqual(
          expect.arrayContaining([
            ['firm', []],
            ['Loud words', ['0']],
            ['Bold title', [undefined]],
          ]),
        )
        expect(runs).toEqual(
          expect.arrayContaining([
            ['firm', 'Strong'],
            ['kind', 'Strong'],
            ['Loud words', 'Strong'],
            ['Bold title', 'Strong'],
          ]),
        )
      } finally {
        again.dispose()
      }
    } finally {
      word.dispose()
    }
  } finally {
    session.dispose()
  }
})
it('F05 shows the same first, odd and even page headers and footers after an ODT round trip [cap:DO-70]', () => {
  const cases: readonly (readonly DocumentEdit[])[] = [
    [edge('header', 'all', 'OddHead'), edge('header', 'first', 'FirstHead'), edge('footer', 'all', 'OddFoot')],
    [edge('header', 'all', 'OddHead'), edge('header', 'even', 'EvenHead'), edge('footer', 'even', 'EvenFoot')],
    [edge('footer', 'first', 'FirstFoot')],
  ]
  for (const edges of cases) {
    const session = report(edges)
    try {
      const { bytes, notes, styles } = odt(session)
      expect(notes).not.toMatch(/headers and footers were left out/)
      const [master] = all(styles, 'style:master-page')
      expect(inside(master).map((e) => e.name)).toEqual(
        ['header', 'footer'].flatMap((kind) =>
          ['', '-left', '-first']
            .map((which) => `style:${kind}${which}`)
            .filter((name) => all(master, name).length > 0),
        ),
      )
      const again = opened(bytes)
      try {
        expect(running(again)).toEqual(running(session))
        expect(running(session).flat().length).toBeGreaterThan(0)
      } finally {
        again.dispose()
      }
    } finally {
      session.dispose()
    }
  }
})
it('F05 reads first and left page regions, the older extension name and a separate first page style [cap:DO-70]', () => {
  const loext = 'xmlns:o="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"'
  const pages = '<x:p>One</x:p><x:p x:style-name="P1">Two</x:p><x:p x:style-name="P1">Three</x:p>'
  const master = (inside: string, name = 'Standard', next = '') =>
    `<s:master-page s:name="${name}" s:page-layout-name="A5"${next === '' ? '' : ` s:next-style-name="${next}"`}>${inside}</s:master-page>`
  const file = (masters: string, body = pages) =>
    changedOdt((path, text) =>
      path === 'styles.xml'
        ? text.replace(/<s:master-page .*<\/s:master-page>/s, masters).replace('<d:document-styles ', `$&${loext} `)
        : path === 'content.xml'
          ? text
              .replace(/<d:text>.*<\/d:text>/s, `<d:text>${body}</d:text>`)
              .replace(
                '</d:automatic-styles>',
                '<s:style s:name="F1" s:family="paragraph" s:master-page-name="Opening"/>$&',
              )
          : text,
    )
  const usual = '<s:header><x:p>OddHead</x:p></s:header>'
  const foot = '<s:footer><x:p>OddFoot</x:p></s:footer>'
  const cases: readonly (readonly [Uint8Array, readonly (readonly string[])[]])[] = [
    [
      file(
        master(
          `${usual}<s:header-left><x:p>EvenHead</x:p></s:header-left><s:header-first><x:p>FirstHead</x:p></s:header-first>${foot}`,
        ),
      ),
      [
        ['FirstHead', 'OddFoot'],
        ['EvenHead', 'OddFoot'],
        ['OddFoot', 'OddHead'],
      ],
    ],
    [
      file(
        master(
          `${usual}<s:header-left s:display="false"><x:p>EvenHead</x:p></s:header-left><o:header-first><x:p>FirstHead</x:p></o:header-first>`,
        ),
      ),
      [['FirstHead'], ['OddHead'], ['OddHead']],
    ],
    [
      file(
        master(usual + foot) + master('<s:header><x:p>FirstHead</x:p></s:header>', 'Opening', 'Standard'),
        pages.replace('<x:p>', '<x:p x:style-name="F1">'),
      ),
      [['FirstHead'], ['OddFoot', 'OddHead'], ['OddFoot', 'OddHead']],
    ],
  ]
  for (const [index, [bytes, wanted]] of cases.entries()) {
    const session = opened(bytes)
    try {
      expect([index, running(session)]).toEqual([index, wanted])
      expect(session.notes.join('\n')).not.toMatch(/headers and footers were left out/)
    } finally {
      session.dispose()
    }
  }
})
it('F02 F11 keeps ODT properties in the editable Word file and only the title in every clean copy [cap:DO-70]', () => {
  const said = [
    '<c:title>Launch 2027</c:title><c:subject>Planning</c:subject><c:description>For the board</c:description>',
    '<m:keyword>launch</m:keyword><m:keyword>budget</m:keyword>',
    '<m:initial-creator>Ada Writer</m:initial-creator><c:creator>Ben Editor</c:creator>',
    '<m:creation-date>2026-02-03T04:05:06</m:creation-date><c:date>not a date</c:date>',
  ].join('')
  const base = 'urn:oasis:names:tc:opendocument:xmlns:'
  const names = `xmlns:d="${base}office:1.0" xmlns:m="${base}meta:1.0" xmlns:c="http://purl.org/dc/elements/1.1/"`
  const session = opened(
    changedOdt(
      (_, text) => text,
      [['meta.xml', `<d:document-meta ${names}><d:meta>${said}</d:meta></d:document-meta>`]],
    ),
  )
  try {
    const core = OfficePackage.open(value(session.exportOffice()).bytes).xml('docProps/core.xml')
    expect(inside(core).map((e) => [e.name, textOf(e)])).toEqual([
      ['dc:title', 'Launch 2027'],
      ['dc:subject', 'Planning'],
      ['dc:creator', 'Ada Writer'],
      ['cp:keywords', 'launch, budget'],
      ['dc:description', 'For the board'],
      ['cp:lastModifiedBy', 'Ben Editor'],
      ['dcterms:created', '2026-02-03T04:05:06Z'],
    ])
    const { meta, notes } = odt(session)
    expect(
      all(meta, 'office:meta')
        .flatMap(elementsOf)
        .map((e) => [e.name, textOf(e)]),
    ).toEqual([['dc:title', 'Launch']])
    expect(notes).toMatch(/Only the title/)
    for (const format of ['rtf', 'html'] as const)
      expect(textOfBytes(value(session.exportAs(format)).bytes)).not.toMatch(/Ada Writer|Ben Editor|For the board/)
    const clean = OfficePackage.open(value(session.exportOffice('clean')).bytes).text('docProps/core.xml')
    expect(clean).not.toMatch(/Ada Writer|Ben Editor|For the board/)
  } finally {
    session.dispose()
  }
})
it('F09 converts a document with 40,000 distinct links without scanning them again for each one [cap:DO-70]', () => {
  const links = Array.from(
    { length: 4_000 },
    (_, p) =>
      `<x:p>${Array.from({ length: 10 }, (__, l) => `<x:a l:href="https://example.com/${p}/${l}">a</x:a> `).join('')}</x:p>`,
  )
  const session = opened(odtFixture({ body: links.join('') }))
  try {
    const began = performance.now()
    const { content } = odt(session)
    const took = performance.now() - began
    const targets = all(content, 'text:a').map((e) => e.attributes['xlink:href'])
    expect([targets.length, new Set(targets).size, targets.at(-1)]).toEqual([
      40_000,
      40_000,
      'https://example.com/3999/9',
    ])
    expect(took).toBeLessThan(5_000)
  } finally {
    session.dispose()
  }
}, 120_000)
