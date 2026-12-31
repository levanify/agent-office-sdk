import { Schema, type Result } from 'effect'
import { Amount, UserText } from '@office/core'
import {
  at,
  attribute,
  childrenOf,
  elementsOf,
  isElement,
  notOffice,
  OfficePackage,
  reading,
  relationsPath,
  textOf,
  type Damage,
  type Element,
} from '@office/ooxml'
import { Margin } from '@office/draw'
import { Deck } from '../model/deck.ts'
import { SlideId, seedOf } from '../model/ids.ts'
import { rootPart } from '../model/main-part.ts'
import { bytesPart, withTree, type Part } from '../model/parts.ts'
import { kindOfRelation, type PartRelation } from '../model/relations.ts'
import { withShapeIds } from '../model/shape-tree.ts'
import type { Section, SlideEntry } from '../model/slides.ts'
import { readOwn, type OwnData } from './own-data.ts'
import { formOf } from '../model/deck-forms.ts'
const readAmount = Schema.decodeUnknownSync(Amount),
  readSlideId = Schema.decodeUnknownSync(SlideId),
  readUserText = Schema.decodeUnknownSync(UserText)

export interface OpenedDeck {
  readonly deck: Deck
  readonly notes: readonly string[]
}

const related = (parts: ReadonlyMap<string, Part>, path: string, kind: string): string | undefined =>
  parts.get(path)?.relations.find((r) => !r.external && kindOfRelation(r.type) === kind)?.target
const raw = (relations: ReturnType<OfficePackage['relations']>): readonly PartRelation[] =>
  relations.map((r) => ({ ...r, referenced: false }))

const plainPath = (path: string): string =>
  path
    .replace(/%([0-9a-fA-F]{2})/g, (_, code: string) => String.fromCharCode(Number.parseInt(code, 16)))
    .replace(/#.*$/, '')
export function saysSame(path: string, file: Uint8Array, relations: readonly PartRelation[]): boolean {
  const said = new OfficePackage(new Map([[relationsPath(path), file]])).relations(path),
    plain = (target: string): string => plainPath(target).toLowerCase()
  return (
    said.length === relations.length &&
    said.every((r, i) => {
      const now = relations[i]
      return (
        now !== undefined &&
        r.id === now.id &&
        r.type === now.type &&
        r.external === now.external &&
        plain(r.target) === plain(now.target)
      )
    })
  )
}
function reachable(parts: ReadonlyMap<string, Part>): ReadonlySet<string> {
  const seen = new Set<string>(),
    waiting = [rootPart]
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    if (seen.has(path)) continue
    seen.add(path)
    for (const r of parts.get(path)?.relations ?? []) if (!r.external && parts.has(r.target)) waiting.push(r.target)
  }
  return seen
}
function partsIn(file: OfficePackage): ReadonlyMap<string, Part> {
  const parts = new Map<string, Part>([
    [rootPart, bytesPart('', new Uint8Array(), raw(file.relations('')), file.bytes(relationsPath('')))],
  ])
  const names = new Map(file.paths.map((p) => [p.toLowerCase(), p]))
  const real = (relations: readonly PartRelation[]): readonly PartRelation[] =>
    relations.map((r) =>
      r.external
        ? r
        : {
            ...r,
            target: names.get(r.target.toLowerCase()) ?? names.get(plainPath(r.target).toLowerCase()) ?? r.target,
          },
    )
  for (const path of file.paths) {
    if (path.endsWith('.rels')) continue
    parts.set(
      path,
      bytesPart(
        file.contentType(path) ?? '',
        file.bytes(path) ?? new Uint8Array(),
        real(raw(file.relations(path))),
        file.bytes(relationsPath(path)),
      ),
    )
  }
  const root = parts.get(rootPart)
  if (root !== undefined) parts.set(rootPart, { ...root, relations: real(root.relations) })
  const found = reachable(parts)
  for (const [path, part] of parts) if (!found.has(path)) parts.set(path, { ...part, loose: true })
  return parts
}

function sectionsIn(
  main: Element,
  folded: ReadonlySet<string>,
): { readonly sections: readonly Section[]; readonly slides: ReadonlyMap<string, string> } {
  const slides = new Map<string, string>(),
    sections: Section[] = []
  const list = childrenOf(at(main, 'p:extLst'), 'p:ext')
    .flatMap(elementsOf)
    .find((e) => e.name === 'p14:sectionLst')
  for (const section of childrenOf(list, 'p14:section')) {
    const id =
      attribute(section, 'id') ?? `{${String(sections.length + 1).padStart(8, '0')}-0000-4000-8000-000000000000}`
    sections.push({
      ...(folded.has(id) ? { collapsed: true } : {}),
      id: readUserText(id),
      name: readUserText(attribute(section, 'name') ?? ''),
    })
    for (const slide of childrenOf(at(section, 'p14:sldIdLst'), 'p14:sldId'))
      slides.set(attribute(slide, 'id') ?? '', id)
  }
  return { sections, slides }
}

function slidesIn(
  main: Element,
  sections: ReadonlyMap<string, string>,
  parts: ReadonlyMap<string, Part>,
  own: OwnData,
): readonly SlideEntry[] {
  const used = new Set<string>(),
    entries: SlideEntry[] = []
  for (const slide of childrenOf(at(main, 'p:sldIdLst'), 'p:sldId')) {
    const path = (attribute(slide, 'r:id') ?? '').split('|').at(-1) ?? '',
      number = attribute(slide, 'id') ?? ''
    if (!parts.has(path) || entries.some((e) => e.path === path)) continue
    let id =
      own.slides.get(number)?.id ??
      `p_${number.replace(/\D/g, '') === '' ? `0${entries.length + 1}` : number.replace(/\D/g, '')}`
    for (let again = 2; used.has(id); again++) id = `${id}b${again}`
    used.add(id)
    const section = sections.get(number)
    entries.push({
      id: readSlideId(id),
      path: readUserText(path),
      number: readAmount(Number(number)),
      ...(section === undefined ? {} : { section: readUserText(section) }),
    })
  }
  return entries
}

export const deckFrom = (bytes: Uint8Array, title?: string): Result.Result<OpenedDeck, Damage> =>
  reading(() => readDeck(bytes, title))
export function readDeck(bytes: Uint8Array, title?: string): OpenedDeck {
  const file = OfficePackage.open(bytes),
    parts = new Map(partsIn(file)),
    notes: string[] = []
  const main = related(parts, rootPart, 'officeDocument'),
    mainPart = main === undefined ? undefined : parts.get(main)
  if (main === undefined || mainPart === undefined || formOf(mainPart.type) === undefined)
    notOffice('This is not a PowerPoint file')
  const own = readOwn(parts, main)
  if (own.broken) notes.push('Our comments and links in this file could not be read, and were left out')
  const base = new Deck({ title: '', savedTitle: '', main, slides: [], sections: [], parts, margin: new Margin() }),
    tree = base.tree(main)
  if (tree === undefined || tree.name !== 'p:presentation') notOffice('This is not a PowerPoint file')
  for (const [path, part] of parts)
    if (part.loose !== true && part.type.endsWith('+xml') && base.tree(path) === undefined)
      notOffice('A part of this file is empty, so we cannot read it')
  const { sections, slides: inSections } = sectionsIn(tree, own.folded),
    slides = slidesIn(tree, inSections, parts, own)
  if (slides.length < childrenOf(at(tree, 'p:sldIdLst'), 'p:sldId').length)
    notes.push('A slide is named in the file and is not there. It was left out')
  const listed = new Set<string>(slides.map((s) => s.path))
  for (const [path, part] of parts)
    if (/presentationml\.slide\+xml/.test(part.type) && !listed.has(path)) parts.set(path, { ...part, loose: true })
  for (const entry of slides) {
    const saved = own.slides.get(String(entry.number)),
      part = parts.get(entry.path),
      slide = base.tree(entry.path)
    if (slide === undefined || slide.name !== 'p:sld') notOffice('A slide in this file cannot be read')
    if (saved !== undefined && saved.shapes.size + saved.tables.size + saved.floors.size > 0 && part !== undefined)
      parts.set(
        entry.path,
        withTree(part, withShapeIds(slide, seedOf(entry.id), saved.shapes, saved.tables, saved.floors)),
      )
  }
  const core = related(parts, rootPart, 'core-properties'),
    saved =
      core === undefined
        ? ''
        : textOf(
            elementsOf(base.tree(core) ?? { name: '', attributes: {}, children: [] }).find(
              (e) => isElement(e) && e.name === 'dc:title',
            ),
          )
  const given = title ?? saved
  for (const [path, part] of parts)
    if (/digital-signature/.test(part.type) && path.includes('sig')) {
      notes.push('This file is digitally signed. Editing it breaks the signature')
      break
    }
  if (/macroEnabled/i.test(mainPart.type) || [...parts.values()].some((p) => /vbaProject/.test(p.type)))
    notes.push('This file has macros. They are kept and never run')
  for (const part of parts.values()) {
    if (!/^application\/vnd\.ms-office\.activeX(?:\+xml)?$/i.test(part.type)) continue
    notes.push('This file contains ActiveX controls. They are preserved and never run')
    break
  }
  for (const path of own.parts) parts.delete(path)
  if (own.parts.length > 0)
    parts.set(main, {
      ...(parts.get(main) ?? mainPart),
      relations: (parts.get(main) ?? mainPart).relations.filter((r) => !own.parts.includes(r.target)),
    })
  return {
    deck: new Deck({ title: given, savedTitle: given, main, slides, sections, parts, margin: new Margin(own.margin) }),
    notes,
  }
}
