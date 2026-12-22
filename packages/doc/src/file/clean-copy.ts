import { shownHierarchies } from './shown-hierarchies.ts'
import { drawingType } from '../model/word-hierarchy.ts'
import { mayOpen, ShownPictures, type PictureCutter } from '@office/draw'
import {
  bytesOfText,
  canonicalXml,
  element,
  elementsOf,
  everyElement,
  readXml,
  textOfBytes,
  withAttributes,
  withChildren,
  withoutUnseenTitles,
  writeXml,
  type Element,
  type Node,
  type Relation,
} from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { allowedInDocuments } from '../model/document-names.ts'
import { contentTypes, relationTypes, type Part } from '../model/parts.ts'
import { evenPages } from '../model/section-changes.ts'
import type { CleanFor, Uses } from '../model/shown-memory.ts'
import { acceptAll, settled } from '../model/tracked.ts'
import { isSeparator, noteMarks, unusedEdges } from '../model/what-is-drawn.ts'
import { pathForAll, relationForAll } from './names-in-copies.ts'
import { pruned, reached } from './pruned-parts.ts'
import { allUses, shownStory } from './shown-blocks.ts'
import { keptLooks, shownNumbering, shownSettings, shownStyles } from './shown-styles.ts'

const allowed =
  /^image\/|\.wordprocessingml\.(document\.main|styles|numbering|settings|footnotes|endnotes|header|footer)\+xml$|\.drawingml\.(chart|chartshapes|diagram\w+)\+xml$|\.theme(Override)?\+xml$|ms-office\.(chartex|chartstyle|chartcolorstyle|drawingml\.diagramDrawing)\+xml$|ms-word\.document\.macroEnabled\.main\+xml$/
const pictured: ReadonlySet<string> = new Set(['a:blip', 'v:imagedata', 'v:fill', 'v:stroke']),
  isPicture = (type: string): boolean => type.startsWith('image/')
export const opensOutside = (r: { readonly type: string; readonly target: string }): boolean =>
  r.type === relationTypes.hyperlink && mayOpen(r.target)
const pictureRelation = (path: string): string => relationForAll(`picture ${path}`)
interface Opened {
  readonly known: ReadonlySet<string>
  readonly pictures: (tree: Element) => Element
  readonly links: readonly Relation[]
}

export interface CopyAsked {
  readonly use: CleanFor
  readonly cut?: PictureCutter | undefined
  readonly title?: string | undefined
}
export interface Copied {
  readonly parts: ReadonlyMap<string, Part>
  readonly uncut: ReadonlySet<string>
}
class CleanCopy {
  readonly #doc: DocReader
  readonly #trees: ReadonlyMap<string, Element>
  readonly #use: CleanFor
  readonly #pictures: ShownPictures
  readonly #names = allowedInDocuments()
  readonly #uses: Uses[] = []
  readonly #hierarchies = new Map<string, Element>()
  readonly out = new Map<string, Part>()
  constructor(doc: DocReader, trees: ReadonlyMap<string, Element>, { use, cut }: CopyAsked) {
    this.#doc = doc
    this.#trees = trees
    this.#use = use
    this.#pictures = new ShownPictures('word/media', cut, doc.memory.pictures)
  }
  #stays(path: string): boolean {
    return allowed.test(this.#doc.part(path)?.type ?? '')
  }
  #opened(part: Part): Opened {
    const relations = part.relations.filter((r) => (r.external ? opensOutside(r) : this.#stays(r.target)))
    const links: Relation[] = relations
        .filter((r) => r.external || !isPicture(this.#doc.part(r.target)?.type ?? ''))
        .map((r) => ({ ...r, id: relationForAll(r.id), target: r.external ? r.target : pathForAll(r.target) })),
      given = new Map<string, string>()
    const read = (id: string): Uint8Array | undefined => {
      const r = relations.find((x) => x.id === id && !x.external),
        its = r === undefined ? undefined : this.#doc.part(r.target)?.content
      return its?.kind === 'bytes' ? its.bytes : undefined
    }
    const refer = (target: string): string => {
      const id = given.get(target) ?? pictureRelation(target)
      if (!given.has(target)) links.push({ id, type: relationTypes.image, target, external: false })
      given.set(target, id)
      return id
    }
    return {
      known: new Set(relations.map((r) => r.id)),
      pictures: (tree) => this.#pictures.shown(tree, read, refer),
      links,
    }
  }
  #put(path: string, part: Part, links: readonly Relation[], tree: Element): void {
    this.out.set(pathForAll(path), {
      type: path === this.#doc.main ? contentTypes.document : part.type,
      relations: links,
      content: this.#trees.has(path) ? { kind: 'tree', tree } : { kind: 'bytes', bytes: bytesOfText(writeXml(tree)) },
    })
  }
  story(path: string | undefined, change: (tree: Element) => Element = (tree) => tree): Element | undefined {
    const part = path === undefined ? undefined : this.#doc.part(path),
      root = path === undefined ? undefined : this.#trees.get(path),
      [accepted] = root === undefined ? [] : settled(root, acceptAll)
    if (path === undefined || part === undefined || accepted === undefined || !this.#stays(path)) return undefined
    const { known, pictures, links } = this.#opened(part),
      { tree, uses } = shownStory(change(accepted), {
        formatting: this.#doc.formatting,
        names: this.#names,
        known,
        use: this.#use,
        pictures,
        memory: this.#doc.memory,
      })
    this.#uses.push(uses)
    if (tree !== undefined) {
      const visible = links.some((r) => r.type === drawingType)
        ? links.filter(
            shownHierarchies(this.#doc, path, tree, (path, part) => {
              this.#hierarchies.set(path, part)
            }),
          )
        : links
      this.#put(path, part, visible, tree)
    }
    return tree
  }
  other(path: string | undefined, change: (tree: Element) => Element = (tree) => tree): void {
    const part = path === undefined ? undefined : this.#doc.part(path)
    if (path === undefined || part === undefined || isPicture(part.type) || !this.#stays(path)) return
    const knownHierarchy = this.#hierarchies.get(path)
    if (knownHierarchy) {
      this.#put(path, part, [], knownHierarchy)
      return
    }
    const root =
        this.#trees.get(path) ??
        (part.content.kind === 'bytes' ? readXml(canonicalXml(textOfBytes(part.content.bytes))) : undefined),
      { known, pictures, links } = this.#opened(part)
    const named = (e: Element): Element => {
      const refers = pictured.has(e.name) ? [] : Object.entries(e.attributes).filter(([name]) => name.startsWith('r:')),
        children = e.children.map((c) => (typeof c === 'string' ? c : named(c))),
        next =
          refers.length === 0
            ? e
            : withAttributes(
                e,
                Object.fromEntries(refers.map(([name, id]) => [name, known.has(id) ? relationForAll(id) : undefined])),
              )
      return next === e && children.every((c, i) => c === e.children[i]) ? e : withChildren(next, children)
    }
    const tree = root === undefined ? undefined : this.#names.clean(pictures(named(withoutUnseenTitles(change(root)))))
    if (tree !== undefined) this.#put(path, part, links, tree)
  }
  get uses(): Uses {
    return allUses(this.#uses)
  }
  get uncut(): ReadonlySet<string> {
    return new Set([...this.#pictures.uncut].flatMap((path) => [path, pictureRelation(path)]))
  }
  addPictures(): void {
    for (const [path, { bytes, type }] of this.#pictures.made)
      this.out.set(path, { type, relations: [], content: { kind: 'bytes', bytes } })
  }
}

const without = (e: Element, gone: (c: Element) => boolean): Element => {
  const children = e.children.flatMap((c): readonly Node[] =>
    typeof c === 'string' ? [c] : gone(c) ? [] : [without(c, gone)],
  )
  return children.length === e.children.length && children.every((c, i) => c === e.children[i])
    ? e
    : withChildren(e, children)
}
function withoutLooseMarks(parts: ReadonlyMap<string, Part>, places: ReadonlySet<string>): ReadonlyMap<string, Part> {
  return new Map(
    [...parts].flatMap(([path, part]): readonly (readonly [string, Part])[] => {
      if (part.content.kind !== 'tree') return []
      const gone = new Set(
          [...everyElement(part.content.tree)]
            .filter((e) => e.name === 'w:bookmarkStart' && !places.has(e.attributes['w:name'] ?? ''))
            .map((e) => e.attributes['w:id'] ?? ''),
        ),
        tree = without(
          part.content.tree,
          (e) =>
            (e.name === 'w:bookmarkStart' && !places.has(e.attributes['w:name'] ?? '')) ||
            (e.name === 'w:bookmarkEnd' && gone.has(e.attributes['w:id'] ?? '')),
        )
      return tree === part.content.tree ? [] : [[path, { ...part, content: { kind: 'tree', tree } }]]
    }),
  )
}

export const cleanParts = (
  doc: DocReader,
  trees: ReadonlyMap<string, Element>,
  use: CleanFor = 'file',
  cut?: PictureCutter,
  title = doc.title,
): ReadonlyMap<string, Part> => cleanCopy(doc, trees, { use, cut, title }).parts
export function cleanCopy(doc: DocReader, trees: ReadonlyMap<string, Element>, asked: CopyAsked): Copied {
  const copy = new CleanCopy(doc, trees, asked),
    even = evenPages(doc),
    done = new Set<string>(),
    edges = new Set<string>()
  const body = copy.story(doc.main, (tree) => {
      const sections = [...everyElement(tree)].filter((e) => e.name === 'w:sectPr'),
        unused = unusedEdges(sections, even)
      for (const e of sections.flatMap(elementsOf)) {
        const path = unused.has(e) ? undefined : doc.relation(doc.main, e.attributes['r:id'])?.target
        if (path !== undefined) edges.add(path)
      }
      return unused.size === 0 ? tree : without(tree, (e) => unused.has(e))
    }),
    referred = new Set(
      body === undefined ? [] : [...everyElement(body)].map((e) => `${e.name} ${e.attributes['w:id'] ?? ''}`),
    )
  for (const path of edges) copy.story(path)
  for (const kind of ['footnotes', 'endnotes'] as const)
    copy.story(doc.related(kind), (tree) =>
      without(tree, (note) => {
        const mark = noteMarks.get(note.name)
        return mark !== undefined && !isSeparator(note) && !referred.has(`${mark} ${note.attributes['w:id'] ?? ''}`)
      }),
    )
  const { uses } = copy,
    styles = doc.related('styles'),
    numbering = doc.related('numbering'),
    settings = doc.related('settings'),
    kept = keptLooks(trees.get(styles ?? ''), trees.get(numbering ?? ''), doc.formatting, uses)
  copy.other(styles, (tree) => shownStyles(tree, kept))
  copy.other(numbering, (tree) => shownNumbering(tree, kept))
  copy.other(settings, shownSettings)
  for (const path of [doc.main, styles, numbering, settings, ...doc.stories.map((s) => s.path)]) done.add(path ?? '')
  for (const path of doc.paths) if (!done.has(path)) copy.other(path)
  if (uses.marks) for (const [path, part] of withoutLooseMarks(copy.out, uses.places)) copy.out.set(path, part)
  copy.addPictures()
  const { out } = copy
  out.set('', {
    type: '',
    relations: [
      { id: 'rId1', type: relationTypes.document, target: pathForAll(doc.main), external: false },
      {
        id: 'rId2',
        type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
        target: 'docProps/core.xml',
        external: false,
      },
    ],
    content: { kind: 'bytes', bytes: new Uint8Array() },
  })
  out.set('docProps/core.xml', {
    type: contentTypes.core,
    relations: [],
    content: { kind: 'bytes', bytes: bytesOfText(writeXml(coreProperties(asked.title ?? doc.title))) },
  })
  const used = pruned(out, new Set(out.keys())),
    seen = reached(used)
  return { parts: new Map([...used].filter(([path]) => seen.has(path))), uncut: copy.uncut }
}
export const coreProperties = (title: string): Element =>
  element(
    'cp:coreProperties',
    {
      'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
      'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
      'xmlns:dcterms': 'http://purl.org/dc/terms/',
      'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
    },
    [element('dc:title', {}, [title])],
  )
