import { Margin } from '@office/draw'
import { at, child, childrenOf, element, elementsOf, withChildren, type Element, type Relation } from '@office/ooxml'
import { Doc } from '../model/doc.ts'
import { blockNumbered, PartPath } from '../model/ids.ts'
import { contentTypes, declared, relationTypes, type Part } from '../model/parts.ts'
import { seated } from '../model/story.ts'
import { setting, twips } from '../model/tree.ts'
import { emptyDocument } from './empty-document.ts'
import { OdtBlocks } from './odt-blocks.ts'
import { OdtLists } from './odt-lists.ts'
import { length } from './odt-looks.ts'
import { badOdt, openOdt } from './odt-package.ts'
import { OdtPictures, Relations } from './odt-pictures.ts'
import { OdtStyles, sheetWith } from './odt-styles.ts'
import type { ReadDocument } from './read-document.ts'

const usual = { width: 595.3, height: 841.9, edge: 56.7 } as const
interface Page {
  readonly section: Element
  readonly room: number
  readonly master: Element | undefined
}
function pageOf(styles: Element | undefined, named: string | undefined): Page {
  const masters = childrenOf(child(styles, 'office:master-styles'), 'style:master-page'),
    master =
      masters.find((e) => e.attributes['style:name'] === named) ??
      masters.find((e) => e.attributes['style:name'] === 'Standard') ??
      masters[0]
  const layout = childrenOf(child(styles, 'office:automatic-styles'), 'style:page-layout').find(
      (e) => e.attributes['style:name'] === master?.attributes['style:page-layout-name'],
    ),
    look = child(layout, 'style:page-layout-properties')?.attributes ?? {}
  const size = (name: string, own: number): number => {
    const said = length(look[name])
    return said === undefined || said < 36 ? own : said
  }
  const edge = (side: string): number =>
    Math.max(0, length(look[`fo:margin-${side}`] ?? look['fo:margin']) ?? usual.edge)
  const furniture = (kind: 'header' | 'footer', gap: 'bottom' | 'top'): number => {
    const own = at(layout, `style:${kind}-style`, 'style:header-footer-properties')?.attributes ?? {}
    return child(master, `style:${kind}`) === undefined
      ? 0
      : (length(own['svg:height'] ?? own['fo:min-height']) ?? 0) + (length(own[`fo:margin-${gap}`]) ?? 0)
  }
  const width = size('fo:page-width', usual.width),
    height = size('fo:page-height', usual.height),
    left = edge('left'),
    right = edge('right'),
    top = edge('top'),
    bottom = edge('bottom')
  const section = element('w:sectPr', {}, [
    element('w:pgSz', {
      'w:w': twips(width),
      'w:h': twips(height),
      'w:orient': width > height ? 'landscape' : undefined,
    }),
    element('w:pgMar', {
      'w:top': twips(top + furniture('header', 'bottom')),
      'w:right': twips(right),
      'w:bottom': twips(bottom + furniture('footer', 'top')),
      'w:left': twips(left),
      'w:header': twips(top),
      'w:footer': twips(bottom),
      'w:gutter': 0,
    }),
    element('w:cols', { 'w:space': 720 }),
  ])
  return { section, room: Math.max(36, width - left - right), master }
}
const separators = (name: 'w:footnote' | 'w:endnote'): readonly Element[] =>
  (['separator', 'continuationSeparator'] as const).map((type, i) =>
    element(name, { 'w:type': type, 'w:id': i - 1 }, [
      element('w:p', {}, [element('w:r', {}, [element(`w:${type}`)])]),
    ]),
  )
export function readOdt(bytes: Uint8Array, title: string): ReadDocument {
  const odt = openOdt(bytes),
    template = emptyDocument(title),
    notes = new Set<string>(),
    note = (text: string): void => {
      notes.add(text)
    },
    main = template.main
  const styles = new OdtStyles([odt.styles, odt.content], template.formatting.sheet),
    lists = new OdtLists(odt.styles, styles, note),
    pictures = new OdtPictures(odt.bytes, note)
  let blocks = 200_000,
    characters = 12_000_000,
    marks = 0
  const marked = new Map<string, string>()
  const shared = {
    lists,
    pictures,
    note,
    block: () => {
      if (--blocks < 0) badOdt('Too many paragraphs and cells')
    },
    spend: (count: number) => {
      characters -= count
      if (characters < 0) badOdt('Too much text')
    },
    bookmark: (name: string) => {
      const id = marked.get(name) ?? String(++marks)
      marked.set(name, id)
      return id
    },
  }
  let count = 0
  const next = () => blockNumbered(++count)
  const parts = new Map<string, Part>(
    template.paths.flatMap((path) => {
      const part = template.part(path)
      return part === undefined ? [] : [[path, part] as const]
    }),
  )
  const body = new Relations(main, template.part(main)?.relations)
  const add = (kind: 'numbering' | 'footnotes' | 'endnotes', tree: Element, relations: readonly Relation[]): void => {
    const path = `word/${kind}.xml`
    body.relate(relationTypes[kind], path, false)
    parts.set(path, { type: contentTypes[kind], relations, content: { kind: 'tree', tree } })
  }
  const scope = styles.scope(child(odt.content, 'office:automatic-styles'))
  const noteParts = { footnotes: new Array<Element>(), endnotes: new Array<Element>() },
    noteRelations = {
      footnotes: new Relations('word/footnotes.xml'),
      endnotes: new Relations('word/endnotes.xml'),
    }
  const first = OdtBlocks.firstMaster(odt.body, scope),
    page = pageOf(odt.styles, first)
  const footnote = (e: Element): Element => {
    const kind = e.attributes['text:note-class'] === 'endnote' ? 'endnotes' : 'footnotes',
      one = kind === 'endnotes' ? 'endnote' : 'footnote',
      made = noteParts[kind],
      id = String(made.length + 1)
    const mark = (name: string): Element =>
      element('w:r', {}, [
        element('w:rPr', {}, [setting('w:vertAlign', 'superscript')]),
        element(name, name.endsWith('Reference') ? { 'w:id': id } : {}),
      ])
    const reader = new OdtBlocks({
      ...shared,
      scope,
      lists: child(odt.content, 'office:automatic-styles'),
      name: 'content',
      numbering: lists,
      to: noteRelations[kind],
      footnote: undefined,
      room: page.room,
    })
    const [start = element('w:p'), ...rest] = reader.read(child(e, 'text:note-body') ?? e)
    const properties = child(start, 'w:pPr')
    const space = element('w:r', {}, [element('w:t', { 'xml:space': 'preserve' }, [' '])])
    made.push(
      element(`w:${one}`, { 'w:id': id }, [
        withChildren(start, [
          ...(properties === undefined ? [] : [properties]),
          mark(`w:${one}Ref`),
          space,
          ...start.children.filter((c) => c !== properties),
        ]),
        ...rest,
      ]),
    )
    return mark(`w:${one}Reference`)
  }
  const reader = new OdtBlocks({
    ...shared,
    scope,
    lists: child(odt.content, 'office:automatic-styles'),
    name: 'content',
    numbering: lists,
    to: body,
    footnote,
    room: page.room,
  })
  const content = reader.read(odt.body)
  let section = page.section
  const automatic = child(odt.styles, 'office:automatic-styles')
  for (const kind of ['header', 'footer'] as const) {
    const source = child(page.master, `style:${kind}`)
    if (['left', 'first'].some((which) => child(page.master, `style:${kind}-${which}`) !== undefined))
      note('Separate first and left page headers and footers were left out.')
    if (source === undefined || source.attributes['style:display'] === 'false') continue
    const path = `word/${kind}1.xml`,
      to = new Relations(path)
    const inside = new OdtBlocks({
      ...shared,
      scope: styles.scope(automatic),
      lists: automatic,
      name: 'styles',
      numbering: lists,
      to,
      footnote: undefined,
      room: page.room,
    }).read(source)
    const root = element(kind === 'header' ? 'w:hdr' : 'w:ftr', declared('w', 'r'), [
      ...inside,
      ...(inside.at(-1)?.name === 'w:p' ? [] : [element('w:p')]),
    ])
    parts.set(path, {
      type: contentTypes[kind],
      relations: to.all,
      content: { kind: 'tree', tree: seated(root, next) },
    })
    section = withChildren(section, [
      element(`w:${kind}Reference`, { 'w:type': 'default', 'r:id': body.relate(relationTypes[kind], path, false) }),
      ...section.children,
    ])
  }
  for (const [kind, name] of [
    ['footnotes', 'w:footnote'],
    ['endnotes', 'w:endnote'],
  ] as const) {
    const made = noteParts[kind]
    if (made.length === 0) continue
    const tree = element(`w:${kind}`, declared('w', 'r'), [...separators(name), ...made])
    add(kind, seated(tree, next), noteRelations[kind].all)
  }
  const numbering = lists.tree
  if (numbering !== undefined) add('numbering', numbering, [])
  for (const [path, part] of pictures.parts) parts.set(path, part)
  const sheet = template.tree('word/styles.xml')
  if (sheet !== undefined)
    parts.set('word/styles.xml', {
      type: contentTypes.styles,
      relations: [],
      content: { kind: 'tree', tree: sheetWith(sheet, styles) },
    })
  const tree = element('w:document', declared('w', 'r'), [
    element('w:body', {}, [...content, ...(content.at(-1)?.name === 'w:p' ? [] : [element('w:p')]), section]),
  ])
  parts.set(main, {
    type: contentTypes.document,
    relations: body.all,
    content: { kind: 'tree', tree: seated(tree, next) },
  })
  if (elementsOf(odt.content).some((e) => e.name === 'office:scripts' && elementsOf(e).length > 0))
    note('Scripts were left out.')
  note('ODT conversion keeps text, styles, lists, tables, notes and pictures. Layout is approximate.')
  const doc = new Doc({
    title,
    savedTitle: '',
    main: PartPath.parse(main),
    parts,
    originals: new Map(),
    margin: new Margin(),
  })
  return { doc, notes: [...notes] }
}
