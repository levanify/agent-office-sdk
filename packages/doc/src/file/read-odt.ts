import { Schema } from 'effect'
import { Margin } from '@office/draw'
import { child, element, elementsOf, everyElement, withChildren, type Element, type Relation } from '@office/ooxml'
import { Doc } from '../model/doc.ts'
import { blockNumbered, PartPath } from '../model/ids.ts'
import { contentTypes, declared, relationTypes, type Part } from '../model/parts.ts'
import { seated } from '../model/story.ts'
import { withEdge, type EdgeKind } from '../model/section-changes.ts'
import { put, setting } from '../model/tree.ts'
import { odtProperties } from './core-properties.ts'
import { emptyDocument } from './empty-document.ts'
import { OdtBlocks } from './odt-blocks.ts'
import { OdtLists } from './odt-lists.ts'
import { badOdt, openOdt } from './odt-package.ts'
import { odtPage } from './odt-pages.ts'
import { OdtPictures, Relations } from './odt-pictures.ts'
import { OdtStyles, sheetWith } from './odt-styles.ts'
import type { ReadDocument } from './read-document.ts'

const separators = (name: 'w:footnote' | 'w:endnote'): readonly Element[] =>
  (['separator', 'continuationSeparator'] as const).map((type, i) =>
    element(name, { 'w:type': type, 'w:id': i - 1 }, [
      element('w:p', {}, [element('w:r', {}, [element(`w:${type}`)])]),
    ]),
  )
function sizeOf(source: Element): { readonly elements: number; readonly characters: number } {
  let elements = 0,
    characters = 0
  for (const e of everyElement(source)) {
    elements++
    for (const said of Object.values(e.attributes)) characters += said.length
    for (const c of e.children) if (typeof c === 'string') characters += c.length
  }
  return { elements, characters }
}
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
  const scope = styles.scope(child(odt.content, 'office:automatic-styles'))
  const page = odtPage(odt.styles, OdtBlocks.firstMaster(odt.body, scope), note)
  let blocks = 200_000,
    characters = 12_000_000,
    marks = 0
  const copied = { elements: blocks, characters }
  const marked = new Map<string, string>()
  const shared = {
    lists,
    pictures,
    note,
    master: page.master,
    block: () => {
      if (--blocks < 0) badOdt('Too many paragraphs and cells')
    },
    copies: (source: Element, times: number) => {
      if (times === 0) return
      const size = sizeOf(source)
      copied.elements -= size.elements * times
      copied.characters -= size.characters * times
      if (copied.elements < 0 || copied.characters < 0) badOdt('The repeated rows and cells of a table hold too much')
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
  const noteParts = { footnotes: new Array<Element>(), endnotes: new Array<Element>() },
    noteRelations = {
      footnotes: new Relations('word/footnotes.xml'),
      endnotes: new Relations('word/endnotes.xml'),
    }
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
  const automatic = child(odt.styles, 'office:automatic-styles'),
    written = new Map<Element, string>()
  const region = (kind: EdgeKind, source: Element): string => {
    const known = written.get(source)
    if (known !== undefined) return known
    const path = `word/${kind}${written.size + 1}.xml`,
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
    const relation = body.relate(relationTypes[kind], path, false)
    written.set(source, relation)
    return relation
  }
  const section = page.regions.reduce(
    (made, { kind, pages, source }) => withEdge(made, kind, pages, region(kind, source)),
    page.section,
  )
  const settings = template.tree('word/settings.xml')
  if (page.hasEven && settings !== undefined)
    parts.set('word/settings.xml', {
      type: contentTypes.settings,
      relations: [],
      content: { kind: 'tree', tree: put(settings, setting('w:evenAndOddHeaders', true)) },
    })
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
  const properties = odtProperties(odt.meta)
  if (properties !== undefined) {
    const root = new Relations('', template.part('')?.relations)
    root.relate(relationTypes.core, 'docProps/core.xml', false)
    parts.set('', { type: '', relations: root.all, content: { kind: 'bytes', bytes: new Uint8Array() } })
    parts.set('docProps/core.xml', properties.part)
  }
  const doc = new Doc({
    title,
    savedTitle: properties?.isTitled === true ? title : '',
    main: Schema.decodeUnknownSync(PartPath)(main),
    parts,
    originals: new Map(),
    margin: new Margin(),
  })
  return { doc, notes: [...notes] }
}
