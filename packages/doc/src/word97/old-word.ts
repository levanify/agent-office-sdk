import { element, NotAnOfficeFile, OfficePackage, readCompound, type Element, type Relation } from '@office/ooxml'
import { contentTypes, declared, relationTypes } from '../model/parts.ts'
import { put, setting } from '../model/tree.ts'
import { coreOf, detailsIn } from './file-details.ts'
import { floatingIn, OldDrawings } from './drawn-shapes.ts'
import { openHead, type OldFile } from './file-head.ts'
import { paragraphsIn, runsIn } from './formatted.ts'
import { Losses } from './losses.ts'
import { marksIn, pagesOf, storyStart, type Marks } from './notes-and-marks.ts'
import { listsIn } from './old-lists.ts'
import { textIn } from './pieces.ts'
import { PicturesAndBoxes } from './pictures-and-boxes.ts'
import type { Names } from './run-look.ts'
import { sectionProperties, sectionsIn, type OldSection } from './section-look.ts'
import type { StoredPicture } from './stored-picture.ts'
import { storyBlocks, type StorySource } from './story.ts'
import { wordsIn } from './stream.ts'
import { fontNames, styleIds, styleSheetIn, stylesTree } from './style-sheet.ts'
import { section as sectionCodes } from './codes.data.ts'

const main = 'word/document.xml',
  deepestBox = 4,
  mostBytes = 32 * 1024 * 1024
const headerKinds = [
  ['w:headerReference', 'even'],
  ['w:headerReference', 'default'],
  ['w:footerReference', 'even'],
  ['w:footerReference', 'default'],
  ['w:headerReference', 'first'],
  ['w:footerReference', 'first'],
] as const
export interface FromOldWord {
  readonly pack: OfficePackage
  readonly notes: readonly string[]
}
class Building {
  readonly pack = new OfficePackage(new Map())
  readonly #relations = new Map<string, Relation[]>()
  readonly #pictures = new Map<StoredPicture, string>()
  part(path: string, tree: Element, type: string): void {
    this.pack.setXml(path, tree, type)
  }
  relate(from: string, type: string, target: string): string {
    const all = this.#relations.get(from) ?? [],
      known = all.find((r) => r.type === type && r.target === target)
    if (known !== undefined) return known.id
    const id = `rId${all.length + 1}`
    this.#relations.set(from, [...all, { id, type, target, external: false }])
    return id
  }
  picture(from: string, picture: StoredPicture): string {
    const known = this.#pictures.get(picture) ?? `word/media/image${this.#pictures.size + 1}.${picture.ending}`
    if (!this.#pictures.has(picture)) {
      this.#pictures.set(picture, known)
      this.pack.setBytes(known, picture.bytes, picture.type)
    }
    return this.relate(from, relationTypes.image, known)
  }
  end(): OfficePackage {
    this.relate('', relationTypes.document, main)
    for (const [path, relations] of this.#relations) this.pack.setRelations(path, relations)
    return this.pack
  }
}
const wordNames = (): Readonly<Record<string, string>> => declared('w', 'r', 'wp', 'a', 'pic')

export function fromOldWord(bytes: Uint8Array): FromOldWord {
  if (bytes.length > mostBytes) throw new NotAnOfficeFile('This Word 97–2003 file is over 32 MB')
  const file = openHead(readCompound(bytes)),
    losses = new Losses(),
    text = textIn(file),
    sections = sectionsIn(file),
    paragraphs = paragraphsIn(file, text, new Set(sections.map((s) => s.to))),
    runs = runsIn(file, text.pieces),
    sheet = styleSheetIn(file),
    names: Names = {
      fonts: fontNames(file),
      styles: styleIds(sheet.styles),
      reviewers: wordsIn(file.table('reviewers')),
    },
    marks = marksIn(file, losses),
    lists = listsIn(file, names, losses),
    building = new Building()
  let ids = 100_000,
    drawn = 0
  const nextId = (): number => ++ids,
    nextDrawing = (): string => String(++drawn)
  const drawings = new OldDrawings(file),
    inBody = {
      told: new Set<number>(),
      boxes: pagesOf(file, 'textBoxes', 'textBoxes', 22),
      floating: floatingIn(file, 'floating', 0),
    },
    inEveryHeader = {
      told: new Set<number>(),
      boxes: pagesOf(file, 'headerTextBoxes', 'headerTextBoxes', 22),
      floating: floatingIn(file, 'floatingInHeaders', storyStart(file, 'headers')),
    }
  const sourceFor = (path: string, inHeaders: boolean, depth = 0): StorySource => {
    const { boxes, floating, told } = inHeaders ? inEveryHeader : inBody,
      keep = (picture: StoredPicture): string => building.picture(path, picture),
      pictures = new PicturesAndBoxes(file, drawings, losses, keep, nextDrawing)
    return {
      text: text.text,
      runs,
      paragraphs,
      room: file.room,
      styles: sheet.styles,
      names,
      lists: lists.known,
      marks,
      floating,
      pictures,
      losses,
      nextId,
      words: (index) => {
        const reach = boxes[index - 1]
        if (reach === undefined || reach.to <= reach.from || told.has(index)) return undefined
        told.add(index)
        if (depth >= deepestBox) {
          losses.add('a text box inside many others')
          return undefined
        }
        return storyBlocks(sourceFor(path, inHeaders, depth + 1), withoutLastMark(text.text, reach))
      },
    }
  }
  const settings = settingsOf(file),
    headers = headerParts(file, text.text, sections, (path) => sourceFor(path, true), building),
    body = sourceFor(main, false),
    last = sections.at(-1),
    sectionAt = (index: number): Element =>
      sectionProperties(sections[index]?.settings ?? [], headers.get(index) ?? []),
    byEnd = new Map(sections.slice(0, -1).map((s, i) => [s.to, i])),
    blocks = storyBlocks(body, { from: 0, to: file.lengths.text }, undefined, (end) => {
      const index = byEnd.get(end)
      return index === undefined ? undefined : sectionAt(index)
    })
  building.part(
    main,
    element('w:document', wordNames(), [
      element('w:body', {}, [
        ...blocks,
        last === undefined ? sectionProperties([], []) : sectionAt(sections.length - 1),
      ]),
    ]),
    contentTypes.document,
  )
  noteParts(marks, sourceFor, building)
  commentPart(marks, sourceFor, building)
  const add = (path: string, tree: Element, type: string, relation: string): void => {
    building.part(path, { ...tree, attributes: declared('w', 'r') }, type)
    building.relate(main, relation, path)
  }
  add('word/styles.xml', stylesTree(sheet, names, lists.known, 'en-US'), contentTypes.styles, relationTypes.styles)
  if (lists.tree !== undefined) add('word/numbering.xml', lists.tree, contentTypes.numbering, relationTypes.numbering)
  add('word/settings.xml', settings, contentTypes.settings, relationTypes.settings)
  const core = coreOf(detailsIn(file.details))
  if (core !== undefined) {
    building.part('docProps/core.xml', core, contentTypes.core)
    building.relate('', relationTypes.core, 'docProps/core.xml')
  }
  if (file.has('Macros') || file.has('_VBA_PROJECT_CUR')) losses.add('macros')
  if (file.has('ObjectPool')) losses.add('embedded objects, whose pictures stay')
  if (file.lengths.macros > 0) losses.add('text of old macros')
  if (text.hasQuickLooks) losses.add('formatting of a quickly saved part')
  return { pack: building.end(), notes: losses.notes }
}
function withoutLastMark(
  text: string,
  { from, to }: { readonly from: number; readonly to: number },
): { readonly from: number; readonly to: number } {
  return to - from > 1 && text.charCodeAt(to - 1) === 13 && text.charCodeAt(to - 2) === 13
    ? { from, to: to - 1 }
    : { from, to }
}
function settingsOf(file: OldFile): Element {
  const part = file.table('settings')
  let out = element('w:settings')
  if (!part.holds(0, 12)) return out
  const more = part.byte(5)
  if ((part.byte(6) & 0x20) !== 0) out = put(out, element('w:mirrorMargins'))
  if ((more & 0x80) !== 0) out = put(out, element('w:trackRevisions'))
  out = put(out, setting('w:defaultTabStop', part.word(10)))
  if ((more & 0x10) !== 0) out = put(out, element('w:autoHyphenation'))
  if ((part.byte(0) & 1) !== 0) out = put(out, element('w:evenAndOddHeaders'))
  return out
}
function headerParts(
  file: OldFile,
  text: string,
  sections: readonly OldSection[],
  sourceFor: (path: string) => StorySource,
  building: Building,
): ReadonlyMap<number, readonly Element[]> {
  const pages = pagesOf(file, 'headers', 'headers'),
    out = new Map<number, readonly Element[]>()
  let made = 0
  sections.forEach(({ settings }, i) => {
    const hasFirst = (settings.findLast((one) => one.code === sectionCodes.title)?.value.byte(0) ?? 0) !== 0,
      references = headerKinds.flatMap(([name, type], kind): readonly Element[] => {
        const reach = pages[6 + 6 * i + kind]
        if (reach === undefined || reach.to - reach.from < 2 || (type === 'first' && !hasFirst)) return []
        const isHeader = name === 'w:headerReference',
          path = `word/${isHeader ? 'header' : 'footer'}${++made}.xml`,
          blocks = storyBlocks(sourceFor(path), withoutLastMark(text, reach))
        building.part(
          path,
          element(isHeader ? 'w:hdr' : 'w:ftr', wordNames(), closed(blocks)),
          isHeader ? contentTypes.header : contentTypes.footer,
        )
        return [
          element(name, {
            'w:type': type,
            'r:id': building.relate(main, isHeader ? relationTypes.header : relationTypes.footer, path),
          }),
        ]
      })
    out.set(i, references)
  })
  return out
}
const closed = (blocks: readonly Element[]): readonly Element[] =>
  blocks.at(-1)?.name === 'w:p' ? blocks : [...blocks, element('w:p')]
type SourceFor = (path: string, inHeaders: boolean) => StorySource
function noteParts({ notes, notesText }: Marks, sourceFor: SourceFor, building: Building): void {
  for (const kind of ['footnote', 'endnote'] as const) {
    const pages = notesText[kind]
    if (pages.length === 0) continue
    const path = `word/${kind}s.xml`,
      name = `w:${kind}`,
      source = sourceFor(path, false),
      line = (id: number, type: string): Element =>
        element(name, { 'w:type': type, 'w:id': id }, [
          element('w:p', {}, [element('w:r', {}, [element(`w:${type}`)])]),
        ])
    const written = [...notes.values()].filter((n) => n.kind === kind)
    building.part(
      path,
      element(`${name}s`, wordNames(), [
        line(0, 'separator'),
        line(1, 'continuationSeparator'),
        ...written.map(({ id }, i) => {
          const reach = pages[i]
          return element(name, { 'w:id': id }, closed(reach === undefined ? [] : storyBlocks(source, reach, kind)))
        }),
      ]),
      kind === 'footnote' ? contentTypes.footnotes : contentTypes.endnotes,
    )
    building.relate(main, kind === 'footnote' ? relationTypes.footnotes : relationTypes.endnotes, path)
  }
}
function commentPart({ comments }: Marks, sourceFor: SourceFor, building: Building): void {
  if (comments.size === 0) return
  const path = 'word/comments.xml',
    source = sourceFor(path, false)
  building.part(
    path,
    element(
      'w:comments',
      wordNames(),
      [...comments.values()].map(({ id, by, initials, at, text }) =>
        element(
          'w:comment',
          { 'w:id': id, 'w:author': by, 'w:date': at, 'w:initials': initials },
          closed(storyBlocks(source, text)),
        ),
      ),
    ),
    contentTypes.comments,
  )
  building.relate(main, relationTypes.comments, path)
}
