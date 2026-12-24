import { withoutNote, type PictureCutter } from '@office/draw'
import {
  child,
  element,
  elementsOf,
  isElement,
  readTypes,
  readXml,
  relationsPath,
  relativePath,
  withAttributes,
  withChild,
  withChildren,
  OfficePackage,
  bytesOfText,
  textOfBytes,
  writeXml,
  type Element,
} from '@office/ooxml'
import type { DeckReader } from '../model/deck.ts'
import { bytesPart, treeOf, treePart, withTree, writtenPart, type Part } from '../model/parts.ts'
import { order } from '../model/order.data.ts'
import { positioned } from '../model/moving.ts'
import { putPiece } from '../model/pieces.ts'
import { withScale, type TextFit } from '../model/read-body.ts'
import { changeShape } from '../model/shape-tree.ts'
import { readReference, referencesIn, relationTypes, type PartRelation } from '../model/relations.ts'
import { CleanCopy, cleanRoot } from '../model/clean-copy.ts'
import { masterPath, withoutPreviews } from '../model/print-master.ts'
import { slideFieldValues, numberedTree } from '../model/slide-numbers.ts'
import { undrawnDiagrams } from './undrawn-diagrams.ts'
import { ownSettings, ownText, ownTree } from './own-data.ts'
import { contentTypes, mainTree, rootPart, slideNumbers, targetsOf } from '../model/main-part.ts'
import { saysSame } from './read-deck.ts'

export interface WriteChoice {
  readonly copy: 'full' | 'clean'
  readonly fits?: readonly TextFit[] | undefined
  readonly cut?: PictureCutter | undefined
  readonly title?: string | undefined
}

interface Composed {
  readonly parts: ReadonlyMap<string, Part>
  readonly notes: readonly string[]
}
function withFits(tree: Element, fits: readonly TextFit[]): Element {
  return fits.reduce(
    (now, { shape, scale, position }) =>
      changeShape(now, shape, (e) => {
        const body = child(e, 'p:txBody'),
          settings = child(body, 'a:bodyPr')
        if (position !== undefined) return positioned(e, position)
        return body === undefined || settings === undefined
          ? e
          : putPiece(e, 'text', element('piece', {}, [withChild(body, withScale(settings, scale), order.textBody)]))
      }),
    tree,
  )
}
const jumps: readonly string[] = ['a:hlinkClick', 'a:hlinkMouseOver', 'a:hlinkHover']
function withoutDeadJumps(tree: Element, gone: (path: string) => boolean): Element {
  const dead = (e: Element): boolean => {
    const r = jumps.includes(e.name) ? readReference(e.attributes['r:id']) : undefined
    return r !== undefined && !r.external && gone(r.target)
  }
  const walk = (e: Element): Element => {
    const children = e.children.filter((c) => !isElement(c) || !dead(c)).map((c) => (isElement(c) ? walk(c) : c))
    return children.length === e.children.length && children.every((c, i) => c === e.children[i])
      ? e
      : withChildren(e, children)
  }
  return walk(tree)
}

function handoutPart(part: Part): Part {
  const tree = treeOf(part),
    kept = withoutPreviews(tree)
  return kept === tree ? part : withTree(part, kept)
}
function composed(deck: DeckReader, choice: WriteChoice): Composed {
  const copy = new CleanCopy(deck, choice.cut),
    made = new Map<string, Part>(),
    written = new Map<string, Part>(),
    numbers = slideNumbers(deck.slides),
    here = new Set<string>(deck.slides.map((s) => s.path)),
    fits = new Map<string, readonly TextFit[]>(
      deck.slides.map((s) => [s.path, (choice.fits ?? []).filter((f) => f.slide === s.id)]),
    )
  const main = deck.part(deck.main),
    clean = choice.copy === 'clean',
    core = deck.related(rootPart, 'core-properties')
  if (main === undefined) throw new Error('This deck has no main part')
  const counters = slideFieldValues(deck),
    handout = masterPath(deck, 'handout')
  const mainPart = withTree(main, mainTree(deck, numbers))
  made.set(deck.main, mainPart)
  if (clean) {
    const { root, core: title, corePath } = cleanRoot(deck, choice.title)
    made.set(rootPart, root)
    made.set(corePath, title)
  } else for (const [path, part] of ownParts(deck, mainPart, (id) => numbers.get(id) ?? 0)) made.set(path, part)
  const slideKind = (path: string): boolean => /presentationml\.slide\+xml/.test(deck.part(path)?.type ?? ''),
    gone = (path: string): boolean => slideKind(path) && !here.has(path) && (clean || deck.part(path)?.loose !== true)
  const finished = (path: string): Part | undefined => {
    const picture = copy.pictures.get(path)
    if (picture !== undefined) return bytesPart(picture.type, picture.bytes)
    const first = made.get(path) ?? deck.part(path)
    if (first === undefined || (clean && path !== deck.main && made.has(path))) return first
    const titled = path === core && !clean && deck.title !== deck.savedTitle ? withTitle(first, deck.title) : first
    const linksAway =
      titled.relations.some((r) => gone(r.target)) ||
      (titled.content.kind === 'tree' && referencesIn(titled.content.tree).some((r) => gone(r.target)))
    const part = linksAway ? withTree(titled, withoutDeadJumps(treeOf(titled), gone)) : titled,
      texts = fits.get(path) ?? []
    const fitted = texts.length === 0 ? part : withTree(part, withFits(treeOf(part), texts))
    const value = counters.get(path)
    const tree = value === undefined ? undefined : treeOf(fitted)
    const refreshed = value === undefined || !tree ? undefined : numberedTree(tree, value)
    const numbered = refreshed === undefined || tree === refreshed ? fitted : withTree(fitted, refreshed),
      result = path === handout ? handoutPart(numbered) : numbered
    return clean ? copy.part(result, path) : result
  }
  const waiting = [rootPart]
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    const part = written.has(path) ? undefined : finished(path)
    if (part === undefined) continue
    written.set(path, part)
    for (const target of targetsOf(part)) if (!written.has(target) && !gone(target)) waiting.push(target)
  }
  if (!clean)
    for (const path of deck.paths) {
      const part = deck.part(path)
      if (part?.loose === true && !written.has(path)) written.set(path, part)
    }
  return { parts: written, notes: clean ? undrawnDiagrams(deck, copy, written) : [] }
}
function ownParts(
  deck: DeckReader,
  main: Part,
  numberOf: (id: string) => number,
): readonly (readonly [string, Part])[] {
  const own = ownText(deck, numberOf)
  if (own === undefined) return []
  const free = (pattern: string): string => {
    let n = 1
    while (deck.part(pattern.replace('#', String(n))) !== undefined) n++
    return pattern.replace('#', String(n))
  }
  const data = free('customXml/item#.xml'),
    settings = free('customXml/itemProps#.xml')
  return [
    [
      data,
      treePart('application/xml', ownTree(own), [
        { id: 'rId1', type: relationTypes.customXmlSettings, target: settings, external: false, referenced: false },
      ]),
    ],
    [settings, treePart('application/vnd.openxmlformats-officedocument.customXmlProperties+xml', ownSettings())],
    [
      deck.main,
      {
        ...main,
        relations: [
          {
            id: freeId(main.relations),
            type: relationTypes.customXml,
            target: data,
            external: false,
            referenced: false,
          },
          ...main.relations,
        ],
      },
    ],
  ]
}

function freeId(relations: readonly PartRelation[]): string {
  let id = 'rIdOffice'
  while (relations.some((r) => r.id === id)) id = `${id}1`
  return id
}
function withTitle(part: Part, title: string): Part {
  const tree = treeOf(part),
    next = element(
      'dc:title',
      { 'xmlns:dc': tree.attributes['xmlns:dc'] === undefined ? 'http://purl.org/dc/elements/1.1/' : undefined },
      [title],
    )
  return withTree(
    part,
    withChildren(tree, [...tree.children.filter((c) => !isElement(c) || c.name !== 'dc:title'), next]),
  )
}

const relationsTree = (path: string, relations: readonly PartRelation[]): Element =>
  element(
    'Relationships',
    { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' },
    relations.map((r) =>
      element('Relationship', {
        Id: r.id,
        Type: r.type,
        Target: r.external ? r.target : path === '' ? r.target : relativePath(path, r.target),
        TargetMode: r.external ? 'External' : undefined,
      }),
    ),
  )

function declaredTypes(deck: DeckReader, written: ReadonlyMap<string, Part>, files: readonly string[]): Uint8Array {
  const before = deck.part(contentTypes),
    original = before?.content.kind === 'bytes' ? before.content.bytes : undefined
  const tree =
    original === undefined
      ? element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' })
      : readTypes(textOfBytes(original))
  const defaults = new Map(
    elementsOf(tree)
      .filter((e) => e.name === 'Default')
      .map((e) => [(e.attributes['Extension'] ?? '').toLowerCase(), e.attributes['ContentType'] ?? '']),
  )
  const own = new Map(
    elementsOf(tree)
      .filter((e) => e.name === 'Override')
      .map((e) => [(e.attributes['PartName'] ?? '').toLowerCase(), e]),
  )
  const here = new Set([...written.keys(), ...files].map((p) => `/${p}`.toLowerCase())),
    added: Element[] = []
  if (!defaults.has('rels') && files.some((p) => p.endsWith('.rels') && !own.has(`/${p}`.toLowerCase()))) {
    defaults.set('rels', 'application/vnd.openxmlformats-package.relationships+xml')
    added.push(
      element('Default', {
        Extension: 'rels',
        ContentType: 'application/vnd.openxmlformats-package.relationships+xml',
      }),
    )
  }
  const changed = new Map<string, string>()
  for (const [path, part] of written) {
    if (path === rootPart || path === contentTypes) continue
    const name = `/${path}`.toLowerCase(),
      ending = path.slice(path.lastIndexOf('.') + 1).toLowerCase(),
      declared = own.get(name)?.attributes['ContentType'] ?? defaults.get(ending) ?? ''
    if (declared === part.type) continue
    if (own.has(name)) {
      changed.set(name, part.type)
      continue
    }
    if (!defaults.has(ending) && ending !== 'xml' && !path.slice(path.lastIndexOf('/') + 1).startsWith('.')) {
      defaults.set(ending, part.type)
      added.push(element('Default', { Extension: ending, ContentType: part.type }))
    } else added.push(element('Override', { PartName: `/${path}`, ContentType: part.type }))
  }
  const kept = elementsOf(tree).filter(
    (e) => e.name !== 'Override' || here.has((e.attributes['PartName'] ?? '').toLowerCase()),
  )
  if (original !== undefined && added.length === 0 && changed.size === 0 && kept.length === elementsOf(tree).length)
    return original
  const renamed = kept.map((e) => {
    const next = changed.get((e.attributes['PartName'] ?? '').toLowerCase())
    return next === undefined ? e : withAttributes(e, { ContentType: next })
  })
  return bytesOfText(
    writeXml(
      withChildren(tree, [
        ...renamed.filter((e) => e.name === 'Default'),
        ...added.filter((e) => e.name === 'Default'),
        ...renamed.filter((e) => e.name !== 'Default'),
        ...added.filter((e) => e.name !== 'Default'),
      ]),
    ),
  )
}

const stale: readonly string[] = [
  'HeadingPairs',
  'TitlesOfParts',
  'Slides',
  'Words',
  'Paragraphs',
  'Notes',
  'HiddenSlides',
]
function withoutOldTitles(
  files: ReadonlyMap<string, Uint8Array>,
  deck: DeckReader,
  parts: ReadonlyMap<string, Part>,
): ReadonlyMap<string, Uint8Array> {
  const about = deck.related(rootPart, 'extended-properties'),
    before = about === undefined ? undefined : files.get(about)
  if (about === undefined || before === undefined) return files
  const list = elementsOf(
    elementsOf(deck.tree(deck.main) ?? element('p:presentation')).find((e) => e.name === 'p:sldIdLst') ??
      element('p:sldIdLst'),
  ).map((e) => readReference(e.attributes['r:id'])?.target)
  const same =
    list.length === deck.slides.length &&
    deck.slides.every((s, i) => {
      const content = parts.get(s.path)?.content
      return s.path === list[i] && (content?.kind !== 'tree' || files.get(s.path) === content.original)
    })
  const tree = readXml(textOfBytes(before))
  return same
    ? files
    : new Map([
        ...files,
        [
          about,
          bytesOfText(
            writeXml(
              withChildren(
                tree,
                tree.children.filter((c) => !isElement(c) || !stale.includes(c.name)),
              ),
            ),
          ),
        ],
      ])
}

export interface WrittenDeck {
  readonly bytes: Uint8Array
  readonly notes: readonly string[]
}
export function writeDeck(deck: DeckReader, choice: WriteChoice = { copy: 'full' }): WrittenDeck {
  const { parts, notes } = composed(deck, choice),
    files = new Map<string, Uint8Array>()
  for (const path of [...parts.keys()].sort()) {
    const part = parts.get(path)
    if (part === undefined || path === contentTypes) continue
    const { bytes, relations } = writtenPart(
      part.content.kind === 'tree' ? withTree(part, withoutNote(part.content.tree)) : part,
    )
    if (path !== rootPart) files.set(path, bytes)
    const before = deck.part(path)?.relationsFile
    if (before !== undefined && saysSame(path, before, relations)) files.set(relationsPath(path), before)
    else if (relations.length > 0) files.set(relationsPath(path), bytesOfText(writeXml(relationsTree(path, relations))))
  }
  files.set(contentTypes, declaredTypes(deck, parts, [...files.keys()]))
  return {
    bytes: new OfficePackage(choice.copy === 'full' ? withoutOldTitles(files, deck, parts) : files).save(),
    notes,
  }
}
