import { isRefusal, type Refusal } from '@office/core'
import { documents, type DocumentEdit } from '@office/doc'
import { shelfContext } from '@office/draw'
import { elementsOf, everyElement, readXml, textOf, textOfBytes, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { odtFixture } from './odt-fixture.ts'
import { hasWord, readRtf, rtfGroups, rtfText, rtfWords } from './rtf-reader.ts'

const host = { context: shelfContext }
type Session = ReturnType<typeof documents.create>
function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
const edge = (kind: 'header' | 'footer', pages: 'all' | 'first' | 'even', text: string): DocumentEdit => ({
  edit: 'setHeaderFooter',
  section: 'all',
  kind,
  pages,
  content: [{ paragraph: text }],
})
function report(edges: readonly DocumentEdit[]): Session {
  const session = documents.create('Plan {2027}', host)
  value(session.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Body text' }] }, ...edges]))
  return session
}
const regions = ['header', 'headerf', 'headerl', 'headerr', 'footer', 'footerf', 'footerl', 'footerr']
function furniture(session: Session) {
  const rtf = readRtf(value(session.exportAs('rtf')).bytes),
    groups = [...rtfGroups(rtf)]
  return {
    regions: regions.flatMap((word) =>
      groups.filter((g) => hasWord(g, word)).map((g) => [word, rtfText(g, true).trim()] as const),
    ),
    switches: ['titlepg', 'facingp'].map((word) => rtfWords(rtf, word).length),
    title: groups.filter((g) => hasWord(g, 'info')).map((g) => rtfText(g, true)),
  }
}
function web(session: Session) {
  const { bytes, notes } = value(session.exportAs('html')),
    text = textOfBytes(bytes),
    root = readXml(text.slice(text.indexOf('\n') + 1))
  const named = (name: string): readonly Element[] => [...everyElement(root)].filter((e) => e.name === name)
  return { named, notes: notes.join('\n') }
}
it('F05 writes first, even and usual page headers and footers and the title to RTF [cap:DO-71]', () => {
  const all = [edge('header', 'all', 'Odd head'), edge('footer', 'all', 'Odd foot')]
  const cases = [
    [
      all,
      [
        ['header', 'Odd head'],
        ['footer', 'Odd foot'],
      ],
      [0, 0],
    ],
    [
      [...all, edge('header', 'first', 'First head')],
      [
        ['header', 'Odd head'],
        ['headerf', 'First head'],
        ['footer', 'Odd foot'],
        ['footerf', 'Odd foot'],
      ],
      [1, 0],
    ],
    [
      [...all, edge('footer', 'even', 'Even foot')],
      [
        ['headerl', 'Odd head'],
        ['headerr', 'Odd head'],
        ['footerl', 'Even foot'],
        ['footerr', 'Odd foot'],
      ],
      [0, 1],
    ],
  ] as const
  for (const [edges, wanted, switches] of cases) {
    const session = report(edges)
    try {
      expect(furniture(session)).toMatchObject({ switches, title: ['Plan {2027}'] })
      expect(furniture(session).regions.filter(([, text]) => text !== '')).toEqual(wanted)
    } finally {
      session.dispose()
    }
  }
})
it('F05 shows the page header above and the footer below the text of an HTML copy [cap:DO-71]', () => {
  const imported = value(documents.importOffice(odtFixture(), 'Launch.odt', host))
  try {
    const { named, notes } = web(imported)
    const [main] = named('main')
    const shown = (main === undefined ? [] : elementsOf(main)).map((e) => [e.name, textOf(e)])
    expect(shown[0]).toEqual(['header', 'Internal plan'])
    expect(shown.at(-1)).toEqual(['footer', 'Page 1'])
    expect(shown.at(-2)?.[1]).toContain('Excluding tax')
    expect(notes).toMatch(/header and footer appear once/i)
    expect(notes).not.toMatch(/left out/)
  } finally {
    imported.dispose()
  }
  const session = report([edge('header', 'all', 'Odd <head>'), edge('header', 'first', 'First head')])
  try {
    const { named, notes } = web(session)
    expect(named('header').map((e) => textOf(e))).toEqual(['First head'])
    expect(named('footer')).toEqual([])
    expect(notes).toMatch(/other page headers and footers were left out/i)
  } finally {
    session.dispose()
  }
  const plain = report([])
  try {
    const { named, notes } = web(plain)
    expect([...named('header'), ...named('footer')]).toEqual([])
    expect(notes).not.toMatch(/header/i)
  } finally {
    plain.dispose()
  }
})
