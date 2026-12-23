import type { PlainElement } from '../../src/engines/plain-xml.ts'
import { chartFacts } from './chart-facts.ts'
import { diagramFacts } from './motion-facts.ts'
import {
  attribute,
  child,
  children,
  elements,
  flag,
  every,
  type Facts,
  local,
  Noted,
  numberOf,
  Package,
  setting,
  words,
  textOr,
} from './parts.ts'

const twips = (text: string | undefined): number | undefined => {
  const value = numberOf(text)
  return value === undefined ? undefined : value / 20
}
export function written(one: PlainElement): string {
  return elements(one)
    .map((its) => {
      const name = local(its.name)
      if (name === 't') return words(its)
      if (name === 'tab') return local(one.name) === 'r' ? '\t' : ''
      if (name === 'br') return '\n'
      if (['del', 'moveFrom', 'pPr', 'rPr', 'instrText', 'drawing', 'pict', 'AlternateContent'].includes(name))
        return ''
      return written(its)
    })
    .join('')
}
class Story {
  readonly #file: Package
  readonly #path: string
  readonly #styles: ReadonlyMap<string, string>
  constructor(file: Package, path: string, styles: ReadonlyMap<string, string>) {
    this.#file = file
    this.#path = path
    this.#styles = styles
  }
  paragraph(noted: Noted, place: string, one: PlainElement): void {
    const look = child(one, 'pPr'),
      style = attribute(child(look, 'pStyle'), 'val')
    noted.say(place + ' text', written(one))
    noted.say(place + ' style', style === undefined ? 'Normal' : (this.#styles.get(style) ?? style))
    noted.say(place + ' align', attribute(child(look, 'jc'), 'val') ?? 'start')
    for (const [name, says] of [
      ['keepNext', 'with next'],
      ['keepLines', 'lines together'],
      ['pageBreakBefore', 'on a new page'],
    ] as const)
      noted.say(place + ' ' + says, child(look, name) === undefined ? undefined : setting(child(look, name)))
    noted.say(place + ' space after', twips(attribute(child(look, 'spacing'), 'after')))
    noted.say(place + ' list level', numberOf(attribute(child(look, 'numPr', 'ilvl'), 'val')))
    noted.say(
      place + ' in a list',
      child(look, 'numPr', 'numId') === undefined ? undefined : attribute(child(look, 'numPr', 'numId'), 'val') !== '0',
    )
    const run = every(one, 'r').find((its) => child(its, 't') !== undefined),
      face = child(run, 'rPr')
    noted.say(place + ' bold', setting(child(face, 'b')))
    noted.say(place + ' italic', setting(child(face, 'i')))
    noted.say(
      place + ' size',
      numberOf(attribute(child(face, 'sz'), 'val')) === undefined
        ? undefined
        : Number(attribute(child(face, 'sz'), 'val')) / 2,
    )
    noted.say(place + ' colour', attribute(child(face, 'color'), 'val'))
    for (const [mark, detail, says] of [
      ['color', 'val', 'colours'],
      ['rFonts', 'ascii', 'fonts'],
    ] as const)
      noted.say(
        place + ' ' + says,
        textOr(
          [...new Set(children(one, 'r').flatMap((its) => attribute(child(its, 'rPr', mark), detail) ?? []))].join(
            ' | ',
          ),
          undefined,
        ),
      )
    const link = every(one, 'hyperlink')[0]
    noted.say(
      place + ' link',
      link === undefined
        ? undefined
        : (this.#file.target(this.#path, attribute(link, 'id')) ?? '#' + attribute(link, 'anchor')),
    )
  }
  table(noted: Noted, place: string, one: PlainElement): void {
    const rows = children(one, 'tr')
    noted.say(place + ' rows', rows.length)
    noted.say(place + ' columns', children(child(one, 'tblGrid'), 'gridCol').length)
    noted.say(place + ' heading rows', rows.filter((row) => setting(child(row, 'trPr', 'tblHeader'))).length)
    for (const [r, row] of rows.entries())
      for (const [c, cell] of children(row, 'tc').entries()) {
        const its = place + ' ' + String.fromCharCode(65 + c) + (r + 1),
          look = child(cell, 'tcPr'),
          down = child(look, 'vMerge')
        noted.say(its + ' text', children(cell, 'p').map(written).join('\n'))
        noted.say(its + ' spans', numberOf(attribute(child(look, 'gridSpan'), 'val')) ?? 1)
        noted.say(its + ' down', down === undefined ? 'alone' : (attribute(down, 'val') ?? 'continue'))
        noted.say(its + ' fill', attribute(child(look, 'shd'), 'fill'))
        for (const [n, inner] of children(cell, 'tbl').entries()) this.table(noted, its + ' table ' + (n + 1), inner)
      }
  }
}
const inOrder = (body: PlainElement | undefined): readonly PlainElement[] =>
  elements(body).flatMap((one) => (local(one.name) === 'sdt' ? inOrder(child(one, 'sdtContent')) : [one]))

function section(noted: Noted, file: Package, main: string, place: string, one: PlainElement): void {
  const size = child(one, 'pgSz'),
    margins = child(one, 'pgMar')
  noted.say(place + ' width', twips(attribute(size, 'w')))
  noted.say(place + ' height', twips(attribute(size, 'h')))
  noted.say(place + ' direction', attribute(size, 'orient') ?? 'portrait')
  for (const side of ['left', 'right', 'top', 'bottom'])
    noted.say(place + ' ' + side + ' margin', twips(attribute(margins, side)))
  noted.say(place + ' gutter', twips(attribute(margins, 'gutter')))
  noted.say(place + ' gutter on the right', setting(child(one, 'rtlGutter')))
  const frame = child(one, 'pgBorders')
  noted.say(place + ' border on', frame === undefined ? undefined : (attribute(frame, 'display') ?? 'allPages'))
  noted.say(place + ' border depth', frame === undefined ? undefined : (attribute(frame, 'zOrder') ?? 'front'))
  noted.say(place + ' border from', frame === undefined ? undefined : (attribute(frame, 'offsetFrom') ?? 'text'))
  for (const edge of elements(frame))
    noted.say(
      place + ' ' + local(edge.name) + ' border',
      [
        attribute(edge, 'val'),
        Number(attribute(edge, 'sz')) / 8,
        attribute(edge, 'color'),
        attribute(edge, 'space'),
      ].join(' '),
    )
  noted.say(place + ' first page differs', setting(child(one, 'titlePg')))
  noted.say(place + ' begins', attribute(child(one, 'type'), 'val') ?? 'nextPage')
  noted.say(place + ' number look', attribute(child(one, 'pgNumType'), 'fmt') ?? 'decimal')
  noted.say(place + ' number start', numberOf(attribute(child(one, 'pgNumType'), 'start')))
  for (const kind of ['header', 'footer'])
    for (const reference of children(one, kind + 'Reference')) {
      const path = file.target(main, attribute(reference, 'id'))
      noted.say(
        place + ' ' + kind + ' ' + (attribute(reference, 'type') ?? 'default'),
        path === undefined ? undefined : every(file.xml(path), 'p').map(written).join('\n'),
      )
      for (const anchor of every(path === undefined ? undefined : file.xml(path), 'anchor')) {
        const its = place + ' ' + kind + ' ' + (attribute(reference, 'type') ?? 'default') + ' drawing'
        noted.say(its + ' behind', attribute(anchor, 'behindDoc') === '1')
        noted.say(its + ' description', attribute(child(anchor, 'docPr'), 'descr'))
        noted.say(its + ' alpha', numberOf(attribute(every(anchor, 'alphaModFix')[0], 'amt')))
        noted.say(its + ' text alpha', numberOf(attribute(every(anchor, 'alpha')[0], 'val')))
      }
    }
}
export function documentFacts(bytes: Uint8Array): Facts {
  const file = new Package(bytes),
    noted = new Noted(),
    main = file.main(),
    body = child(file.xml(main), 'body'),
    styles = new Map(
      children(file.xml(file.linked(main, 'styles')[0] ?? ''), 'style').map((one) => [
        attribute(one, 'styleId') ?? '',
        attribute(child(one, 'name'), 'val') ?? '',
      ]),
    )
  const story = new Story(file, main, styles)
  let [paragraphs, tables, sections] = [0, 0, 0]
  for (const one of inOrder(body)) {
    if (local(one.name) === 'p') story.paragraph(noted, 'paragraph ' + ++paragraphs, one)
    if (local(one.name) === 'tbl') story.table(noted, 'table ' + ++tables, one)
    const inside = child(one, 'pPr', 'sectPr') ?? (local(one.name) === 'sectPr' ? one : undefined)
    if (inside !== undefined) section(noted, file, main, 'section ' + ++sections, inside)
  }
  noted.say('paragraphs', paragraphs)
  noted.say('tables', tables)
  noted.say('sections', sections)
  const settings = file.xml(file.linked(main, 'settings')[0] ?? ''),
    lock = child(settings, 'documentProtection')
  noted.say('odd and even pages differ', setting(child(settings, 'evenAndOddHeaders')))
  noted.say('facing pages mirror', setting(child(settings, 'mirrorMargins')))
  noted.say('words are broken', setting(child(settings, 'autoHyphenation')))
  noted.say('locked for', flag(attribute(lock, 'enforcement')) ? attribute(lock, 'edit') : 'nothing')
  for (const [n, control] of every(body, 'sdt')
    .filter((one) => ['checkbox', 'dropDownList', 'comboBox'].some((kind) => child(one, 'sdtPr', kind) !== undefined))
    .entries()) {
    const its = 'control ' + (n + 1),
      look = child(control, 'sdtPr'),
      tick = child(look, 'checkbox', 'checked')
    noted.say(its + ' text', written(control))
    noted.say(its + ' ticked', tick === undefined ? undefined : setting(tick))
    noted.say(
      its + ' choices',
      textOr(
        every(look, 'listItem')
          .map((item) => attribute(item, 'displayText') ?? attribute(item, 'value'))
          .join(' | '),
        undefined,
      ),
    )
  }
  if (body !== undefined) diagramFacts(noted, 'document', file, main, body)
  noted.say(
    'subject marks',
    textOr(
      every(body, 'instrText')
        .flatMap((one) => /XE "([^"]+)"/.exec(words(one))?.[1] ?? [])
        .join(' | '),
      undefined,
    ),
  )
  for (const [kind, one] of [
    ['footnote', 'footnotes'],
    ['endnote', 'endnotes'],
  ] as const) {
    const notes = children(file.xml(file.linked(main, one)[0] ?? ''), kind).filter(
      (note) => attribute(note, 'type') === undefined,
    )
    noted.say(one, notes.length)
    for (const [n, note] of notes.entries())
      noted.say(kind + ' ' + (n + 1) + ' text', children(note, 'p').map(written).join('\n').trim())
  }
  for (const [name, says] of [
    ['ins', 'insertions'],
    ['del', 'deletions'],
    ['moveFrom', 'moves away'],
    ['moveTo', 'moves here'],
    ['rPrChange', 'format changes'],
  ] as const) {
    const all = every(body, name).filter(
      (one) => attribute(one, 'author') !== undefined && (name === 'rPrChange' || every(one, 'r').length > 0),
    )
    noted.say(says, all.length)
    noted.say(
      says + ' by',
      textOr([...new Set(all.map((one) => attribute(one, 'author') ?? ''))].sort().join(' | '), undefined),
    )
  }
  const codes = [
    ...every(body, 'fldSimple').map((one) => attribute(one, 'instr') ?? ''),
    ...every(body, 'instrText').map(words),
  ]
    .map((one) => one.trim())
    .filter(Boolean)
  noted.say(
    'fields',
    textOr(
      codes
        .map((one) => one.split(/\s+/)[0] ?? '')
        .sort()
        .join(' '),
      'none',
    ),
  )
  noted.say(
    'bookmarks',
    textOr(
      every(body, 'bookmarkStart')
        .map((one) => attribute(one, 'name') ?? '')
        .filter((one) => !one.startsWith('_'))
        .sort()
        .join(' '),
      'none',
    ),
  )
  for (const [n, one] of file
    .linked(main, 'comments')
    .flatMap((path) => children(file.xml(path), 'comment'))
    .entries())
    noted.say('comment ' + (n + 1) + ' text', children(one, 'p').map(written).join('\n'))
  noted.say('pictures', every(body, 'pic').length)
  let charts = 0
  for (const one of every(body, 'chart')) {
    const path = file.target(main, attribute(one, 'id'))
    if (path !== undefined) chartFacts(noted, file, path, 'chart ' + ++charts)
  }
  return noted.facts
}
