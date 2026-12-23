import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { childrenOf, everyElement, OfficePackage, readXml, textOf, textOfBytes, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { dot, odtFixture, story, type Changes } from './odt-fixture.ts'
import { hasWord, readRtf, rtfGroups, rtfRows, rtfText, rtfWords } from './rtf-reader.ts'

type Session = ReturnType<typeof documents.create>
type Format = 'rtf' | 'html'
interface Copy {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: string
  readonly notes: readonly string[]
}
interface Converts {
  readonly exportAs: (format: Format) => Copy | Refusal
}
const types = { rtf: 'application/rtf', html: 'text/html' } as const
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const open = (changes?: Changes) =>
  value(documents.importOffice(odtFixture(changes), 'Launch.odt', { context: shelfContext }))
function written(session: Omit<Session, 'exportAs'> & Converts, format: Format): Copy {
  const copy = value(session.exportAs(format))
  expect([copy.type, copy.ending]).toEqual([types[format], format])
  expect(value(session.exportAs(format)).bytes).toEqual(copy.bytes)
  return copy
}
function page(bytes: Uint8Array): Element {
  const text = textOfBytes(bytes)
  expect(text).toMatch(/^<!DOCTYPE html>\n/)
  return readXml(text.slice(text.indexOf('\n') + 1))
}
const all = (root: Element | undefined, name: string) =>
  root === undefined ? [] : [...everyElement(root)].filter((e) => e.name === name)
const target = 'https://example.com/a?b=1&c=2'

it('F01 transfers styled lists, links, merged and nested tables, notes and pictures through RTF [cap:DO-71]', () => {
  const session = open()
  try {
    const { bytes } = written(session, 'rtf')
    expect(bytes.every((b) => b === 10 || (b >= 32 && b < 127))).toBe(true)
    const rtf = readRtf(bytes)
    const groups = [...rtfGroups(rtf)]
    const text = rtfText(rtf)
    expect(text).toContain('Launch plan\nShip on time  and\tsafely, see the plan.\nDraft\nReview\nPublish\nBudget\n')
    const bold = groups.find((g) => rtfText(g) === 'on time')
    expect(bold === undefined ? [] : ['b', 'ul'].map((word) => hasWord(bold, word))).toEqual([true, true])
    expect(groups.filter((g) => hasWord(g, 's')).map((g) => rtfText(g))).toContain('Pull quote;')
    const link = groups.filter((g) => hasWord(g, 'field')).map((g) => rtfText(g, true))
    expect(link).toContain(`HYPERLINK "${target}"the plan`)
    const level = groups.find((g) => hasWord(g, 'listlevel') && rtfWords(g, 'levelstartat')[0]?.value === 3)
    expect(level === undefined ? '' : rtfText(level)).toContain(')')
    expect(groups.filter((g) => hasWord(g, 'listtext')).map((g) => rtfText(g).trim())).toEqual(['3)', '•', '4)'])
    expect(rtfWords(rtf, 'ls').filter(({ value: list }) => list !== undefined).length).toBeGreaterThan(3)
    const count = (word: string) => rtfWords(rtf, word).length
    expect(['row', 'nestrow', 'nestcell', 'pagebb'].map(count)).toEqual([3, 1, 2, 1])
    expect(rtfRows(rtf, ['trhdr', 'clvmgf', 'clvmrg'])).toEqual([['trhdr'], ['clvmgf'], ['clvmrg']])
    expect(rtfWords(rtf, 'cell')).toHaveLength(8)
    expect(groups.filter((g) => hasWord(g, 'footnote')).map((g) => rtfText(g))).toEqual([
      expect.stringContaining('Excluding tax'),
    ])
    const [picture] = groups.filter((g) => hasWord(g, 'pngblip'))
    const hex = picture?.items.filter((item) => typeof item === 'string').join('') ?? ''
    expect(Uint8Array.from(hex.match(/../g) ?? [], (two) => Number.parseInt(two, 16))).toEqual(dot)
    expect(rtfWords(rtf, 'picwgoal')[0]?.value).toBe(1440)
    expect(groups.filter((g) => hasWord(g, 'header')).map((g) => rtfText(g).trim())).toEqual(['Internal plan'])
  } finally {
    session.dispose()
  }
})
it('F01 transfers styled lists, links, merged and nested tables, notes and pictures through HTML [cap:DO-71]', () => {
  const session = open()
  try {
    const { bytes, notes } = written(session, 'html')
    const root = page(bytes)
    expect(all(root, 'h1').map((e) => textOf(e))).toEqual(['Launch plan'])
    expect(all(root, 'p').map((e) => textOf(e))).toContain('Ship on time  and\tsafely, see the plan.')
    const run = all(root, 'span').find((e) => textOf(e) === 'on time')
    expect(run?.attributes['style']).toMatch(/font-weight:bold/)
    expect(run?.attributes['style']).toMatch(/underline/)
    const [list] = all(root, 'ol')
    expect(list?.attributes).toMatchObject({ start: '3', type: '1' })
    expect(childrenOf(list, 'li').map((e) => textOf(childrenOf(e, 'p')[0]))).toEqual(['Draft', 'Publish'])
    expect(all(list, 'ul').map((e) => textOf(e))).toEqual(['Review'])
    expect(all(root, 'a').map((e) => e.attributes['href'])).toContain(target)
    const [table] = all(root, 'table')
    expect(all(table, 'table')).toHaveLength(2)
    expect(all(table, 'tr').map((row) => all(row, 'th').length)).toEqual([2, 0, 0, 0])
    expect(all(table, 'th')[0]?.attributes['colspan']).toBe('2')
    expect(all(table, 'td').flatMap((e) => e.attributes['rowspan'] ?? [])).toEqual(['2'])
    const [note] = all(root, 'li').filter((e) => textOf(e).includes('Excluding tax'))
    expect(all(root, 'a').map((e) => e.attributes['href'])).toContain(`#${note?.attributes['id'] ?? ''}`)
    const [image] = all(root, 'img')
    expect(image?.attributes).toMatchObject({ alt: 'Dot' })
    const packed = atob(image?.attributes['src']?.replace('data:image/png;base64,', '') ?? '')
    expect(Uint8Array.from(packed, (letter) => letter.charCodeAt(0))).toEqual(dot)
    expect(notes.join('\n')).toMatch(/header/i)
  } finally {
    session.dispose()
  }
})
it('F04 keeps markup in text and links inert in RTF and HTML copies [cap:DO-71]', () => {
  const words = '{\\rtf1 \\bin9 } <script>alert(1)</script> ]]> &amp; 你好 😀 é'
  const escaped = words.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
  const session = open({
    body: `${story}<x:p>${escaped}</x:p><x:p>See <x:a l:href="https://example.com/q?a=%22&amp;b='{x}'">quoted</x:a> or <x:a l:href="javascript:alert(2)">scripted</x:a></x:p>`,
  })
  try {
    const rtf = readRtf(written(session, 'rtf').bytes)
    expect(rtfText(rtf)).toContain(words)
    expect(rtfWords(rtf, 'bin')).toEqual([])
    expect(rtfWords(rtf, 'rtf')).toHaveLength(1)
    const fields = [...rtfGroups(rtf)].filter((g) => hasWord(g, 'field')).map((g) => rtfText(g, true))
    expect(fields).toContain(`HYPERLINK "https://example.com/q?a=%22&b='{x}'"quoted`)
    expect(fields.join('\n')).not.toMatch(/javascript/i)
    const root = page(written(session, 'html').bytes)
    expect(all(root, 'p').map((e) => textOf(e))).toEqual(expect.arrayContaining([words, 'See quoted or scripted']))
    expect(all(root, 'script')).toEqual([])
    const [policy] = all(root, 'meta').filter((e) => e.attributes['http-equiv'] === 'Content-Security-Policy')
    expect(policy?.attributes['content']).toMatch(/default-src 'none'/)
    const links = all(root, 'a').map((e) => e.attributes['href'] ?? '')
    expect(links).toContain("https://example.com/q?a=%22&b='{x}'")
    for (const link of links) expect(link).toMatch(/^(https:\/\/example\.com\/|#)/)
    for (const e of everyElement(root)) {
      expect(Object.keys(e.attributes).filter((name) => /^on/i.test(name))).toEqual([])
      expect(e.attributes['src'] ?? 'data:').toMatch(/^data:/)
    }
  } finally {
    session.dispose()
  }
})
const gif = 'GIF89a\u0001\0\u0001\0\0\0\0,\0\0\0\0\u0001\0\u0001\0\0\u0002\u0002D\u0001\0;'
const withBadge = (picture: string) =>
  open({
    body: '<x:p>Badge <g:frame v:width="1in" v:height="1in"><g:image l:href="Pictures/badge.gif"/></g:frame></x:p>',
    files: [['Pictures/badge.gif', picture]],
  })
it('F05 keeps a readable GIF picture in RTF as a PNG picture and in HTML as it is [cap:DO-71]', () => {
  const session = withBadge(gif)
  try {
    const rtf = written(session, 'rtf'),
      tree = readRtf(rtf.bytes)
    expect([rtfWords(tree, 'pict').length, rtfWords(tree, 'pngblip').length]).toEqual([1, 1])
    expect(rtf.notes).toContain('GIF pictures were stored as still PNG pictures.')
    const html = written(session, 'html')
    expect(all(page(html.bytes), 'img')[0]?.attributes['src']).toMatch(/^data:image\/gif;base64,R0lG/)
    expect(html.notes.join('\n')).not.toMatch(/GIF|unreadable/)
  } finally {
    session.dispose()
  }
})
it('F06 reports the content that an RTF or HTML copy cannot carry [cap:DO-71]', () => {
  const session = withBadge(gif.slice(0, 13))
  try {
    for (const format of ['rtf', 'html'] as const) {
      const { notes } = written(session, format)
      expect(notes).toContain('A cropped or unreadable picture could not be shown here, so its place is empty.')
      expect(notes.join('\n')).not.toMatch(/GIF/)
      expect(new Set(notes).size).toBe(notes.length)
    }
  } finally {
    session.dispose()
  }
})
it('F11 writes accepted text only and refuses to drop an editing restriction from rich copies [cap:DO-71]', () => {
  const session = open()
  try {
    value(
      session.edit([
        { edit: 'setText', at: 'paragraph 2', part: { find: 'safely' }, tracked: true, text: 'calmly' },
        { edit: 'addComment', at: 'paragraph 2', text: 'Internal remark' },
      ]),
    )
    const texts = [rtfText(readRtf(written(session, 'rtf').bytes), true), textOf(page(written(session, 'html').bytes))]
    for (const text of texts) {
      expect(text).toContain('calmly')
      expect(text).not.toMatch(/safely|Internal remark/)
    }
    const parts = OfficePackage.open(value(session.exportOffice()).bytes)
    const settings = parts.text('word/settings.xml') ?? ''
    const restricted = '$1<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'
    const changed = new TextEncoder().encode(settings.replace(/(<w:settings[^>]*>)/, restricted))
    parts.setBytes('word/settings.xml', changed)
    const locked: Omit<Session, 'exportAs'> & Converts = value(
      documents.importOffice(parts.save(), 'Locked.docx', { context: shelfContext }),
    )
    try {
      for (const format of ['rtf', 'html'] as const)
        expect(locked.exportAs(format)).toHaveProperty('refused', 'unsupported')
    } finally {
      locked.dispose()
    }
  } finally {
    session.dispose()
  }
})
