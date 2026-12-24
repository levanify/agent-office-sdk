import { withoutNote, type PictureCutter } from '@office/draw'
import {
  bytesOfText,
  canonicalXml,
  child,
  element,
  OfficePackage,
  readIfWhole,
  readXml,
  textOfBytes,
  withChildren,
  writeXml,
  type Element,
  type Node,
} from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { withMarks, type Mark } from '../model/marks.ts'
import { relationTypes, treeIn, type Part } from '../model/parts.ts'
import { isThrough } from '../model/story.ts'
import { sameTree, withoutIds } from '../model/tree.ts'
import { cleanCopy } from './clean-copy.ts'
import { corePart, coreProperties } from './core-properties.ts'
import { endnotePlace, endnotesNote, withEndnotePlace } from './endnote-place.ts'
import { closedLibrary } from './library-part.ts'
import { withNamespaces } from './namespaces.ts'
import { withOwnNumbers } from './own-numbers.ts'
import { writeOwnPart } from './own-part.ts'
import { numbersIn, type Counted, type PageOf } from './page-numbers.ts'
import { pruned, reached } from './pruned-parts.ts'
import { hasUnknownPages, pagesNote, withoutEarlyRefresh } from './refresh-marks.ts'
import { withWholeNumbers } from './whole-numbers.ts'
import { withoutLooseNotes } from './loose-notes.ts'
import { WrittenParts } from './written-parts.ts'
import { commentKinds, withoutComments, writeComments } from './write-comments.ts'

export type { PageOf }
export interface WriteChoice extends Counted {
  readonly copy: 'full' | 'clean'
  readonly cut?: PictureCutter
  readonly title?: string
}
export interface WrittenDocument {
  readonly bytes: Uint8Array
  readonly macros: boolean
  readonly notes: readonly string[]
  readonly unreadable: readonly string[]
}
const extensions: ReadonlyMap<string, string> = new Map([
  ['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
  ['xml', 'application/xml'],
  ['png', 'image/png'],
  ['jpeg', 'image/jpeg'],
  ['jpg', 'image/jpeg'],
  ['gif', 'image/gif'],
  ['emf', 'image/x-emf'],
  ['wmf', 'image/x-wmf'],
  ['svg', 'image/svg+xml'],
  ['bin', 'application/vnd.openxmlformats-officedocument.oleObject'],
])
const extensionOf = (path: string): string => path.slice(path.lastIndexOf('.') + 1).toLowerCase()

export function writeDocument(
  doc: DocReader,
  { copy, cut, title, ...counted }: WriteChoice = { copy: 'full' },
): WrittenDocument {
  const written = new WrittenParts(
    new Map(
      doc.paths.flatMap((path): readonly (readonly [string, Part])[] => {
        const part = doc.part(path)
        return part === undefined ? [] : [[path, part]]
      }),
    ),
  )
  const marks: Mark[] = [],
    before = reached(written.all),
    changed = new Set<string>()
  let gone: ReadonlySet<string> = new Set()
  if (copy === 'full') {
    const comments = writeComments(doc, doc.margin.comments),
      own = writeOwnPart(doc, doc.margin)
    marks.push(...(own?.marks ?? []), ...comments.marks)
    ;({ gone } = comments)
    if (comments.kind !== 'same') {
      for (const kind of commentKinds) {
        const path = doc.related(kind)
        if (path !== undefined) written.remove(doc.main, path)
      }
      if (comments.comments !== undefined && comments.extended !== undefined) {
        changed.add('word/comments.xml')
        written.attach(doc.main, 'word/comments.xml', relationTypes.comments, comments.comments)
        written.attach(doc.main, 'word/commentsExtended.xml', relationTypes.commentsExtended, comments.extended)
        for (const { kind, path, part } of comments.details ?? [])
          written.attach(doc.main, path, relationTypes[kind], part)
      }
    }
    if (own !== undefined) {
      const path = written.free('customXml/item#.xml'),
        about = path.replace('item', 'itemProps')
      written.attach(doc.main, path, relationTypes.customXml, {
        ...own.part,
        relations: [{ id: 'rId1', type: `${relationTypes.customXml}Props`, target: about, external: false }],
      })
      written.set(about, own.properties)
    }
    if (doc.title !== doc.savedTitle) titled(written, doc.title)
  }
  const parts = written.all,
    numbers = numbersIn(doc, counted),
    endnotes = endnotePlace(doc),
    settings = doc.related('settings')
  const trees = new Map(
    [...parts].flatMap(([path]) => {
      const tree = doc.tree(path)
      return tree === undefined
        ? []
        : endnotes !== undefined && path === settings
          ? [[path, withEndnotePlace(tree, endnotes)] as const]
          : [[path, marked(tree, marks, gone, doc.story(path) === undefined ? undefined : numbers)] as const]
    }),
  )
  const clean = copy === 'clean' ? cleanCopy(doc, trees, { use: 'file', cut, title }) : undefined,
    ready =
      clean?.parts ??
      new Map(
        [...parts].map(([path, part]): readonly [string, Part] => {
          const tree = trees.get(path)
          return [path, tree === undefined ? part : { ...part, content: { kind: 'tree', tree } }]
        }),
      )
  const numbered = withWholeNumbers(
    withoutLooseNotes(
      doc,
      new Map(
        [...ready].flatMap(([path, part]) => {
          const tree = treeIn(part)
          return tree === undefined
            ? []
            : [[path, withoutIds(path === doc.related('glossary') ? closedLibrary(tree) : tree)] as const]
        }),
      ),
    ),
  )
  const done = new Map<string, Part>()
  let unknownPages = false
  for (const [path, part] of ready) {
    const tree = numbered.get(path),
      original = doc.original(path)
    if (tree === undefined) {
      done.set(path, withoutChartNote(part))
      continue
    }
    if (copy === 'full' && original !== undefined && sameTree(tree, readXml(canonicalXml(textOfBytes(original))))) {
      done.set(path, { ...part, content: { kind: 'bytes', bytes: original } })
      continue
    }
    changed.add(path)
    const calm = withoutEarlyRefresh(tree)
    unknownPages ||= hasUnknownPages(calm)
    done.set(path, { ...part, content: { kind: 'tree', tree: withNamespaces(withOwnNumbers(calm)) } })
  }
  const kept = changed.size === 0 && copy === 'full' ? done : withoutSignature(pruned(done, changed, before))
  return {
    bytes: packed(kept, doc.main),
    macros: [...kept.keys()].some((p) => p.endsWith('vbaProject.bin')),
    notes: [...(unknownPages ? [pagesNote] : []), ...(endnotes?.mixed === true ? [endnotesNote] : [])],
    unreadable: clean?.unreadable ?? [],
  }
}
function withoutChartNote(part: Part): Part {
  if (part.content.kind !== 'bytes' || !part.type.endsWith('.chartex+xml')) return part
  const tree = readIfWhole(canonicalXml(textOfBytes(part.content.bytes))),
    next = tree === undefined ? undefined : withoutNote(tree)
  return next === undefined || next === tree ? part : { ...part, content: { kind: 'tree', tree: next } }
}
function marked(
  tree: Element,
  marks: readonly Mark[],
  gone: ReadonlySet<string>,
  numbers: ((p: Element) => Element) | undefined,
): Element {
  const walk = (e: Element): Element => {
    if (e.name === 'w:p') {
      const next = withMarks(e, marks)
      return numbers === undefined ? next : numbers(next)
    }
    if (!isThrough(e.name)) return e
    const children = e.children.map((c) => (typeof c === 'string' ? c : walk(c)))
    return children.every((c, i) => c === e.children[i]) ? e : withChildren(e, children)
  }
  const next = marks.length === 0 && numbers === undefined ? tree : walk(tree)
  return gone.size === 0 ? next : withoutComments(next, gone)
}
function titled(parts: WrittenParts, title: string): void {
  const path = parts.all.get('')?.relations.find((r) => r.type === relationTypes.core)?.target
  if (path === undefined || !parts.all.has(path)) {
    parts.attach('', 'docProps/core.xml', relationTypes.core, corePart(coreProperties(title)))
    return
  }
  const next = element('dc:title', {}, [title])
  parts.rewrite(path, (root) => {
    if (root === undefined) return coreProperties(title)
    const old = child(root, 'dc:title')
    return old === undefined
      ? {
          ...root,
          attributes: { ...root.attributes, 'xmlns:dc': 'http://purl.org/dc/elements/1.1/' },
          children: [next, ...root.children],
        }
      : withChildren(
          root,
          root.children.map((c): Node => (c === old ? next : c)),
        )
  })
}
function withoutSignature(parts: ReadonlyMap<string, Part>): ReadonlyMap<string, Part> {
  if (![...parts.keys()].some((p) => p.startsWith('_xmlsignatures/'))) return parts
  return new Map(
    [...parts]
      .filter(([path]) => !path.startsWith('_xmlsignatures/'))
      .map(([path, part]) => [
        path,
        path === ''
          ? { ...part, relations: part.relations.filter((r) => !r.target.startsWith('_xmlsignatures/')) }
          : part,
      ]),
  )
}
function packed(parts: ReadonlyMap<string, Part>, main: string): Uint8Array {
  const used = new Set([...parts.keys()].map(extensionOf)),
    defaults = [...extensions].filter(([ending]) => ending === 'rels' || ending === 'xml' || used.has(ending))
  const overrides = [...parts]
    .sort(([a], [b]) => (a < b ? -1 : 1))
    .filter(([path, part]) => path !== '' && extensions.get(extensionOf(path)) !== part.type && part.type !== '')
  const types = element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }, [
    ...defaults.map(([ending, type]) => element('Default', { Extension: ending, ContentType: type })),
    ...overrides.map(([path, part]) => element('Override', { PartName: `/${path}`, ContentType: part.type })),
  ])
  const pack = new OfficePackage(new Map([['[Content_Types].xml', bytesOfText(writeXml(types))]])),
    order = ['', main, ...[...parts.keys()].filter((p) => p !== '' && p !== main).sort()]
  for (const path of order) {
    const part = parts.get(path)
    if (part === undefined) continue
    if (path !== '')
      pack.setBytes(path, part.content.kind === 'bytes' ? part.content.bytes : bytesOfText(writeXml(part.content.tree)))
    pack.setRelations(
      path,
      [...part.relations].sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)),
    )
  }
  return pack.save()
}
