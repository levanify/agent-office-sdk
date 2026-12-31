import { Schema } from 'effect'
import { UserText, type ArtifactId, type Context } from '@office/core'
import { LinkId, SourceId } from '@office/draw'
import type { Element } from '@office/ooxml'
import { carryLayout, carryParts, ownedBy, partTargets, renamedTargets, withFreshIds, withoutJumps } from './carry.ts'
import { addingPart, type DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import type { SlideId } from './ids.ts'
import { newNotes } from './notes.ts'
import { treePart, withRenamedTargets } from './parts.ts'
import { kindOfRelation, relationTypes } from './relations.ts'
import type { SlideEntry } from './slides.ts'
import { newName, newSlideId } from './targets.ts'
import { sectionAfter } from './sections.ts'
const readLinkId = Schema.decodeUnknownSync(LinkId),
  readSourceId = Schema.decodeUnknownSync(SourceId)

export const pathForSlide = (id: SlideId): string => `ppt/slides/slide-${id.slice(2)}.xml`
export const slideType = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
export const layoutRelation = (path: string) =>
  ({ id: 'rId1', type: relationTypes.layout, target: path, external: false, referenced: false }) as const
export const addingSlide = (
  deck: DeckReader,
  id: SlideId,
  after: SlideId | 'start' | 'end',
  notesFrom?: SlideEntry['notesFrom'],
): DeckChange => ({
  kind: 'addSlide',
  entry: {
    id,
    path: Schema.decodeUnknownSync(UserText)(pathForSlide(id)),
    section: sectionAfter(deck, after),
    ...(notesFrom === undefined ? {} : { notesFrom }),
  },
  after,
})

export function marginCopies(
  source: DeckReader,
  from: string,
  to: string,
  named: ReadonlyMap<string, string>,
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] {
  const moved = (at: string): UserText | undefined => {
    if (at !== from && !at.startsWith(`${from}/`)) return undefined
    const parts = at
      .slice(from.length + 1)
      .split('/')
      .filter((p) => p !== '')
    return parts[0] === 'notes'
      ? undefined
      : Schema.decodeUnknownSync(UserText)([to, ...parts.map((p) => named.get(p) ?? p)].join('/'))
  }
  return [
    ...source.margin.links.flatMap((link): readonly DeckChange[] => {
      const at = moved(link.at),
        id = readLinkId(`l_${newName(context)}`)
      return at === undefined ? [] : [{ kind: 'link', id, link: { ...link, id, at } }]
    }),
    ...source.margin.sources.flatMap((entry): readonly DeckChange[] => {
      const at = moved(entry.at),
        id = readSourceId(`o_${newName(context)}`)
      return at === undefined ? [] : [{ kind: 'source', id, source: { ...entry, id, at } }]
    }),
  ]
}

const dropped: readonly string[] = ['slideLayout', 'notesSlide', 'comments', 'slide']
export interface NotesAlong {
  readonly body: Element
  readonly from: ArtifactId
}
export interface Origin {
  readonly artifact: ArtifactId
  readonly notes: NotesAlong | undefined
}
export function copiedSlide(
  deck: DeckReader,
  source: DeckReader,
  slide: SlideEntry,
  after: SlideId | 'start' | 'end',
  context: Pick<Context, 'ids'>,
  origin?: Origin,
): readonly DeckChange[] {
  const part = source.part(slide.path),
    before = source.tree(slide.path),
    layout = source.related(slide.path, 'slideLayout')
  if (part === undefined || before === undefined) throw new Error('That slide has no content')
  const here = deck === source,
    id = newSlideId(context),
    path = pathForSlide(id),
    fresh = withFreshIds(here ? before : withoutJumps(before), context)
  const target =
    layout === undefined || here ? { path: layout, changes: [] } : carryLayout(source, deck, layout, context)
  const beside = part.relations.filter(
    (r) =>
      !r.referenced &&
      !dropped.includes(kindOfRelation(r.type)) &&
      !r.type.startsWith('http://schemas.microsoft.com/office/2018/10/relationships/comments'),
  )
  const notesPath = here ? source.related(slide.path, 'notesSlide') : undefined
  const notes = notesPath === undefined ? undefined : source.part(notesPath)
  const insideNotes = notes === undefined ? [] : partTargets(notes)
  const carried = carryParts(
    source,
    deck,
    [...ownedBy(fresh.tree), ...beside.filter((r) => !r.external).map((r) => r.target), ...insideNotes],
    context,
    origin?.artifact,
  )
  const reserved = new Set(beside.filter((r) => kindOfRelation(r.type) === 'diagramDrawing').map((r) => r.id))
  let next = 1
  function keptId() {
    while (reserved.has('rIdKept' + next)) next++
    return 'rIdKept' + next++
  }
  const notesId = reserved.has('rIdNotes1') ? keptId() : 'rIdNotes1'
  const relations = [
    ...(target.path === undefined
      ? []
      : [{ ...layoutRelation(target.path), id: reserved.has('rId1') ? keptId() : 'rId1' }]),
    ...beside.map((r) => ({
      ...r,
      id: reserved.has(r.id) ? r.id : keptId(),
      target: r.external ? r.target : (carried.renamed.get(r.target) ?? r.target),
    })),
  ]
  const notesCopy =
    notesPath === undefined
      ? undefined
      : Schema.decodeUnknownSync(UserText)(`ppt/notesSlides/notes-${newName(context)}.xml`)
  const withNotes =
    notesCopy === undefined
      ? relations
      : [
          ...relations,
          { id: notesId, type: relationTypes.notes, target: notesCopy, external: false, referenced: false },
        ]
  return [
    ...target.changes,
    ...carried.changes,
    addingPart(path, treePart(part.type, withRenamedTargets(fresh.tree, carried.renamed), withNotes)),
    addingSlide(deck, id, after, here ? slide.notesFrom : origin?.notes?.from),
    ...(notesPath === undefined || notesCopy === undefined
      ? []
      : [
          {
            kind: 'copyPart' as const,
            from: Schema.decodeUnknownSync(UserText)(notesPath),
            path: notesCopy,
            renamed: [
              { from: slide.path, to: Schema.decodeUnknownSync(UserText)(path) },
              ...renamedTargets(insideNotes, carried.renamed),
            ],
          },
        ]),
    ...(origin?.notes === undefined ? [] : newNotes(deck, path, notesId, withoutJumps(origin.notes.body), context)),
    ...marginCopies(source, slide.id, id, fresh.named, context),
  ]
}
