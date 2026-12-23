import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import {
  child,
  childrenOf,
  everyElement,
  OfficePackage,
  readXml,
  textOf,
  textOfBytes,
  unpackFiles,
  type Element,
} from '@office/ooxml'
import { expect, it } from 'vitest'
import { dot, odtFixture, story, type Changes } from './odt-fixture.ts'

type Session = ReturnType<typeof documents.create>
interface Copy {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notes?: readonly string[]
}
interface Converts {
  readonly exportAs?: (format: 'odt') => Copy | Refusal
}
const type = 'application/vnd.oasis.opendocument.text'
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const taken = (bytes: Uint8Array) => documents.importOffice(bytes, 'Launch.ODT', { context: shelfContext })
function open(bytes: Uint8Array) {
  const session = taken(bytes)
  expect(session).not.toHaveProperty('refused')
  return value(session)
}
function written(session: Omit<Session, 'exportAs'> & Converts): Copy {
  expect(session).toHaveProperty('exportAs')
  const copy = session.exportAs?.('odt')
  if (copy === undefined) throw new Error('Missing ODT copy')
  return value(copy)
}
const lines = (session: Session) => JSON.stringify(value(session.read()).text?.map(({ kind, text }) => [kind, text]))
const word = (session: Session, path = 'word/document.xml'): Element => {
  const tree = OfficePackage.open(value(session.exportOffice()).bytes).xml(path)
  if (tree === undefined) throw new Error('Missing ' + path)
  return tree
}
const all = (root: Element | undefined, name: string) =>
  root === undefined ? [] : [...everyElement(root)].filter((e) => e.name === name)
const part = (bytes: Uint8Array, path: string) => readXml(textOfBytes(unpackFiles(bytes).get(path) ?? new Uint8Array()))
const holding = (root: Element, text: string) => all(root, 'w:p').find((p) => textOf(p).includes(text))

it('F01 edits a styled ODT paragraph and reopens the same lists, page break and nested table [cap:DO-70]', () => {
  const session = open(odtFixture())
  try {
    expect(lines(session)).toContain('Launch plan')
    expect(lines(session)).toContain('Ship on time  and\\tsafely, see the plan.')
    value(
      session.edit([
        { edit: 'replaceText', find: 'on time', replacement: 'early', matchCase: true, wholeWords: false },
      ]),
    )
    const copy = written(session)
    expect(copy).toMatchObject({ type, ending: 'odt' })
    expect(written(session).bytes).toEqual(copy.bytes)
    const next = open(copy.bytes)
    try {
      expect(lines(next)).toEqual(lines(session))
      expect(lines(next)).toContain('Ship early  and')
      for (const document of [word(session), word(next)]) {
        const quote = holding(document, 'Ship early')
        const styles = all(quote, 'w:pStyle').map((e) => e.attributes['w:val'])
        expect(styles).toHaveLength(1)
        const numbered = all(document, 'w:p').filter((p) => all(p, 'w:numPr').length > 0)
        expect(numbered.map((p) => [textOf(p), all(p, 'w:ilvl')[0]?.attributes['w:val']])).toEqual([
          ['Draft', '0'],
          ['Review', '1'],
          ['Publish', '0'],
        ])
        expect(all(holding(document, 'Budget'), 'w:pageBreakBefore')).toHaveLength(1)
        const tables = all(document, 'w:tbl')
        expect(tables).toHaveLength(2)
        expect(
          all(tables[0], 'w:tbl')
            .slice(1)
            .map((nested) => textOf(nested)),
        ).toEqual(['Rail40'])
        expect(all(tables[0], 'w:gridSpan').map((e) => e.attributes['w:val'])).toEqual(['2'])
        expect(all(tables[0], 'w:vMerge').map((e) => e.attributes['w:val'])).toEqual(['restart', undefined])
        expect(all(tables[0], 'w:tblHeader')).toHaveLength(1)
      }
      value(
        next.edit([
          { edit: 'replaceText', find: 'Ship early', replacement: 'Ship soon', matchCase: true, wholeWords: false },
        ]),
      )
      expect(lines(next)).toContain('Ship soon')
      value(next.undo())
      expect(lines(next)).toEqual(lines(session))
    } catch (problem) {
      next.dispose()
      throw problem
    }
    next.dispose()
    value(session.undo())
    expect(lines(session)).toContain('Ship on time')
  } finally {
    session.dispose()
  }
})
it('F02 keeps ODT styles, numbering, links, notes, pictures and page furniture in DOCX [cap:DO-70]', () => {
  const session = open(odtFixture())
  try {
    const parts = OfficePackage.open(value(session.exportOffice()).bytes)
    const styles = childrenOf(parts.xml('word/styles.xml'), 'w:style')
    const named = (name: string) => styles.find((e) => child(e, 'w:name')?.attributes['w:val'] === name)
    const quote = named('Pull quote')
    expect(all(quote, 'w:color').map((e) => e.attributes['w:val'])).toEqual(['AA3300'])
    expect(all(quote, 'w:jc').map((e) => e.attributes['w:val'])).toEqual(['center'])
    expect(all(quote, 'w:ind').map((e) => e.attributes['w:left'])).toEqual(['567'])
    expect(all(named('heading 1'), 'w:sz').map((e) => e.attributes['w:val'])).toEqual(['36'])
    const document = word(session)
    expect(all(holding(document, 'Ship on time'), 'w:pStyle')[0]?.attributes['w:val']).toBe(
      quote?.attributes['w:styleId'],
    )
    const run = all(document, 'w:r').find((r) => textOf(r) === 'on time')
    expect(all(run, 'w:b')).toHaveLength(1)
    expect(all(run, 'w:u')[0]?.attributes['w:val']).toBe('single')
    expect(all(run, 'w:shd')[0]?.attributes['w:fill']).toBe('FFFF00')
    const list = value(session.read({ what: 'object' }))
    expect(JSON.stringify(list)).toContain('3)')
    expect(
      parts
        .relations('word/document.xml')
        .filter((r) => r.external)
        .map((r) => r.target),
    ).toEqual(['https://example.com/a?b=1&c=2'])
    expect(textOf(parts.xml('word/footnotes.xml'))).toContain('Excluding tax')
    expect(all(document, 'w:pgSz')[0]?.attributes).toMatchObject({ 'w:w': '8391', 'w:h': '11906' })
    const furniture = parts.relations('word/document.xml').filter((r) => /\/(header|footer)$/.test(r.type))
    expect(furniture.map((r) => textOf(parts.xml(r.target)))).toEqual(
      expect.arrayContaining([expect.stringContaining('Internal plan'), expect.stringContaining('Page')]),
    )
    const pictures = parts.paths.filter((path) => path.startsWith('word/media/'))
    expect(pictures.map((path) => parts.bytes(path))).toEqual([dot])
    expect(all(document, 'wp:extent')[0]?.attributes).toMatchObject({ cx: '914400', cy: '457200' })
  } finally {
    session.dispose()
  }
})
it('F06 writes ODT parts that an independent reader can follow and reports what it left out [cap:DO-70]', () => {
  const session = open(odtFixture())
  try {
    const { bytes, notes } = written(session)
    expect(textOfBytes(bytes.slice(30, 38))).toBe('mimetype')
    expect(bytes.slice(8, 10)).toEqual(new Uint8Array(2))
    expect(textOfBytes(bytes.slice(38, 38 + type.length))).toBe(type)
    const content = part(bytes, 'content.xml')
    const styles = part(bytes, 'styles.xml')
    const manifest = childrenOf(part(bytes, 'META-INF/manifest.xml'), 'manifest:file-entry')
    expect(new Set(manifest.map((e) => e.attributes['manifest:full-path']))).toEqual(
      new Set(['/', ...unpackFiles(bytes).keys()].filter((p) => p !== 'mimetype' && p !== 'META-INF/manifest.xml')),
    )
    const [heading] = all(content, 'text:h')
    expect([textOf(heading), heading?.attributes['text:outline-level']]).toEqual(['Launch plan', '1'])
    const [outer, inner] = all(content, 'text:list')
    expect(all(outer, 'text:list-item').map((e) => textOf(childrenOf(e, 'text:p')[0]))).toEqual([
      'Draft',
      'Review',
      'Publish',
    ])
    expect(textOf(inner)).toBe('Review')
    const list = [...all(content, 'text:list-style'), ...all(styles, 'text:list-style')].find(
      (e) => e.attributes['style:name'] === outer?.attributes['text:style-name'],
    )
    expect(childrenOf(list, 'text:list-level-style-number')[0]?.attributes).toMatchObject({
      'text:level': '1',
      'style:num-format': '1',
      'style:num-suffix': ')',
      'text:start-value': '3',
    })
    expect(all(styles, 'style:style').map((e) => e.attributes['style:display-name'])).toContain('Pull quote')
    const [table] = all(content, 'table:table')
    expect(all(table, 'table:covered-table-cell')).toHaveLength(2)
    expect(all(table, 'table:table')).toHaveLength(2)
    expect(all(content, 'text:a').map((e) => e.attributes['xlink:href'])).toEqual(['https://example.com/a?b=1&c=2'])
    expect(all(content, 'text:note').map(textOf).join()).toContain('Excluding tax')
    const [picture] = all(content, 'draw:image')
    expect(unpackFiles(bytes).get(picture?.attributes['xlink:href'] ?? '')).toEqual(dot)
    expect(all(styles, 'style:page-layout-properties')[0]?.attributes['fo:page-width']).toMatch(/^419\.5/)
    expect(textOf(all(styles, 'style:header')[0])).toBe('Internal plan')
    expect(notes?.length).toBeGreaterThan(0)
  } finally {
    session.dispose()
  }
})
it('F03 refuses damaged, restricted and oversized ODT input without a partial document [cap:DO-70]', () => {
  const p = '<x:p>Safe</x:p>'
  const bad: readonly Changes[] = [
    { media: 'application/vnd.oasis.opendocument.text-master' },
    { files: [['META-INF/documentsignatures.xml', '<a/>']] },
    { body: `<x:section x:name="A" x:display="none">${p}</x:section>` },
    { body: `<x:section x:name="A" x:protected="true">${p}</x:section>` },
    { body: '<x:p><x:hidden-text x:string-value="secret">secret</x:hidden-text></x:p>' },
    {
      body: `<t:table><t:table-column t:number-columns-repeated="64"/><t:table-row t:number-rows-repeated="1"><t:table-cell t:number-columns-repeated="64">${p}</t:table-cell></t:table-row></t:table>`,
    },
    {
      body: `<t:table><t:table-column/><t:table-row t:number-rows-repeated="900000"><t:table-cell>${p}</t:table-cell></t:table-row></t:table>`,
    },
    {
      body: `<t:table><t:table-column/><t:table-row><t:table-cell t:number-columns-spanned="-1">${p}</t:table-cell></t:table-row></t:table>`,
    },
    { body: '<x:p><x:s x:c="99999999"/></x:p>' },
    { body: `<x:p>${'<x:span>'.repeat(400)}deep${'</x:span>'.repeat(400)}</x:p>` },
    {
      body: `${'<t:table><t:table-column/><t:table-row><t:table-cell>'.repeat(34)}${p}${'</t:table-cell></t:table-row></t:table>'.repeat(34)}`,
    },
  ]
  for (const [index, changes] of bad.entries()) {
    const result = taken(odtFixture(changes))
    if (!isRefusal(result)) result.dispose()
    expect([index, result]).toEqual([index, expect.objectContaining({ refused: 'invalid' })])
    expect([index, isRefusal(result) ? result.message : '']).toEqual([index, expect.stringContaining('ODT')])
  }
})
it('F04 never keeps a remote or scripted ODT target and reports each omission [cap:DO-70]', () => {
  const session = open(
    odtFixture({
      body: `${story}<x:p>Click <x:a l:href="javascript:alert(1)">here</x:a> or <x:a l:href="../other.odt">there</x:a></x:p>
<x:p><g:frame v:width="1in" v:height="1in"><g:image l:href="https://tracker.example/pixel.png"/></g:frame><g:frame><g:image l:href="../../secret.png"/></g:frame>Shown</x:p>
<x:section x:name="Linked"><x:section-source l:href="file:///etc/passwd"/><x:p>Cached words</x:p></x:section>
<x:p>Noted<d:annotation><x:p>private remark</x:p></d:annotation></x:p>`,
    }),
  )
  try {
    expect(lines(session)).toContain('Click here or there')
    expect(lines(session)).toContain('Cached words')
    const parts = OfficePackage.open(value(session.exportOffice()).bytes)
    const targets = parts.paths.flatMap((path) => parts.relations(path).filter((r) => r.external))
    expect(targets.map((r) => r.target)).toEqual(['https://example.com/a?b=1&c=2'])
    const odt = unpackFiles(written(session).bytes)
    for (const file of [...parts.paths.map((path) => parts.bytes(path)), ...odt.values()])
      expect(textOfBytes(file ?? new Uint8Array())).not.toMatch(
        /tracker\.example|javascript:|etc\/passwd|secret\.png|private remark/,
      )
    expect(session.notes.join('\n')).toMatch(/link/i)
    expect(session.notes.join('\n')).toMatch(/picture/i)
    expect(session.notes.join('\n')).toMatch(/comment/i)
  } finally {
    session.dispose()
  }
})
it('F11 writes accepted text only and refuses to drop an editing restriction from an ODT copy [cap:DO-70]', () => {
  const session = open(odtFixture())
  try {
    value(
      session.edit([
        { edit: 'setText', at: 'paragraph 2', part: { find: 'safely' }, tracked: true, text: 'calmly' },
        { edit: 'addComment', at: 'paragraph 2', text: 'Internal remark' },
      ]),
    )
    const files = [...unpackFiles(written(session).bytes).values()].map(textOfBytes).join('\n')
    expect(files).toContain('calmly')
    expect(files).not.toMatch(/safely|Internal remark/)
    const parts = OfficePackage.open(value(session.exportOffice()).bytes)
    const settings = parts.text('word/settings.xml') ?? ''
    parts.setBytes(
      'word/settings.xml',
      new TextEncoder().encode(
        settings.replace(/(<w:settings[^>]*>)/, '$1<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'),
      ),
    )
    const locked: Omit<Session, 'exportAs'> & Converts = value(
      documents.importOffice(parts.save(), 'Locked.docx', { context: shelfContext }),
    )
    try {
      expect(locked.exportAs?.('odt')).toHaveProperty('refused', 'unsupported')
    } finally {
      locked.dispose()
    }
  } finally {
    session.dispose()
  }
})
