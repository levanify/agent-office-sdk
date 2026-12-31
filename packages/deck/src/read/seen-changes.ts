import { Result, Schema } from 'effect'
import { readAs, frozen, UserText, type Recorded, type Role, type StoredEdit } from '@office/core'
import { MarginChange, type StoredMargin } from '@office/draw'
import { CleanCopy } from '../model/clean-copy.ts'
import { isShownPlace, sectionsForAll } from '../model/shown-deck.ts'
import { addingPart, applyChanges, checkChanges, DeckChanges, type DeckChange } from '../model/changes.ts'
import type { Deck, DeckReader } from '../model/deck.ts'
import type { SlideId } from '../model/ids.ts'
import { treePart } from '../model/parts.ts'
import { kindOfRelation } from '../model/relations.ts'
import type { SlideEntry } from '../model/slides.ts'
import { goesAlone, slideCompared } from './shapes-compared.ts'

const inMargin: ReadonlySet<string> = new Set([
  'addComment',
  'replyToComment',
  'editComment',
  'resolveComment',
  'deleteComment',
  'citeSource',
  'removeSource',
  'putMarginBack',
])
const again = 'open it again',
  parts = ['comments', 'links', 'sources'] as const

export function beforeIt(after: DeckReader, undo: readonly StoredEdit[]): Deck | undefined {
  const before = after.copied()
  for (const step of undo) {
    const margin = step.edit === 'putMarginBack' ? readAs(MarginChange, step.recorded) : undefined,
      changes = step.edit === 'putBack' ? readAs(DeckChanges, step.recorded) : undefined
    if (margin !== undefined && Result.isSuccess(margin) && margin.success.texts === undefined) {
      for (const { id, to } of margin.success.comments ?? []) before.margin.putComment(id, to ?? undefined)
      for (const { id, to } of margin.success.links ?? []) before.margin.putLink(id, to ?? undefined)
      for (const { id, to } of margin.success.sources ?? []) before.margin.putSource(id, to ?? undefined)
    } else if (
      changes !== undefined &&
      Result.isSuccess(changes) &&
      checkChanges(before, changes.success) === undefined
    )
      applyChanges(before, changes.success)
    else return undefined
  }
  return before
}
const ofNotes = (deck: DeckReader, path: string): boolean => deck.part(path)?.type.endsWith('notesSlide+xml') === true
function slidesNamed(
  changes: readonly DeckChange[],
  before: DeckReader,
  after: DeckReader,
): ReadonlySet<string> | undefined {
  const named = new Set<string>(),
    hidden = (path: string): boolean => ofNotes(before, path) || ofNotes(after, path)
  for (const c of changes) {
    if (
      c.kind === 'firstSlideNumber' ||
      c.kind === 'presentationPiece' ||
      c.kind === 'chart' ||
      (c.kind === 'partXml' && !hidden(c.path)) ||
      (c.kind === 'relate' && kindOfRelation(c.type) !== 'notesSlide' && !hidden(c.path))
    )
      return undefined
    if ('slide' in c) named.add(c.slide)
  }
  return named
}
const seenEntry = ({ id, path, number, section }: SlideEntry): SlideEntry => ({ id, path, number, section })
function slideListCompared(
  before: DeckReader,
  after: DeckReader,
  copies: { readonly before: CleanCopy; readonly after: CleanCopy },
): readonly DeckChange[] | undefined {
  const here = new Set(after.slides.map((s) => s.id)),
    changes: DeckChange[] = before.slides
      .filter((s) => !here.has(s.id))
      .map((s) => ({ kind: 'removeSlide', slide: s.id })),
    order = before.slides.map((s) => s.id).filter((id) => here.has(id))
  let last: SlideId | 'start' = 'start'
  for (const s of after.slides) {
    const spot: number = last === 'start' ? 0 : order.indexOf(last) + 1
    if (!order.includes(s.id)) {
      const part = after.part(s.path),
        tree = after.tree(s.path),
        shown = tree === undefined ? undefined : copies.after.tree(tree, s.path),
        relations = (part?.relations ?? []).filter(
          (r) => kindOfRelation(r.type) === 'slideLayout' && copies.before.has(r.target),
        )
      if (part === undefined || shown === undefined || relations.length === 0 || !goesAlone(shown)) return undefined
      changes.push(addingPart(s.path, treePart(part.type, shown, relations)), {
        kind: 'addSlide',
        entry: seenEntry(s),
        after: last,
      })
      order.splice(spot, 0, s.id)
    } else if (order[spot] !== s.id) {
      changes.push({ kind: 'moveSlide', slide: s.id, after: last })
      order.splice(order.indexOf(s.id), 1)
      order.splice(last === 'start' ? 0 : order.indexOf(last) + 1, 0, s.id)
    }
    last = s.id
  }
  return changes
}
function sectionsCompared(before: DeckReader, after: DeckReader): readonly DeckChange[] {
  const said = (deck: DeckReader): string =>
    JSON.stringify([
      sectionsForAll(deck),
      after.slides.map((s) => deck.slide(s.id)?.section ?? (deck.slide(s.id) === undefined ? s.section : undefined)),
    ])
  return said(before) === said(after)
    ? []
    : [
        {
          kind: 'setSections',
          sections: sectionsForAll(after),
          slides: after.slides.map((s) => ({ slide: s.id, section: s.section })),
        },
      ]
}
function deckCompared(
  named: ReadonlySet<string>,
  before: DeckReader,
  after: DeckReader,
): readonly DeckChange[] | undefined {
  const copies = { before: new CleanCopy(before), after: new CleanCopy(after) },
    list = slideListCompared(before, after, copies)
  if (list === undefined) return undefined
  const changes = [
    ...(before.title === after.title
      ? []
      : [{ kind: 'title', title: Schema.decodeUnknownSync(UserText)(after.title) } as const]),
    ...list,
  ]
  for (const s of after.slides) {
    const old = before.slide(s.id),
      was = old === undefined ? undefined : before.tree(old.path),
      now = after.tree(s.path)
    if (!named.has(s.id) || old === undefined) continue
    const one = was === undefined ? undefined : copies.before.tree(was, old.path),
      two = now === undefined ? undefined : copies.after.tree(now, s.path),
      found =
        one === undefined ||
        two === undefined ||
        before.related(old.path, 'slideLayout') !== after.related(s.path, 'slideLayout')
          ? 'too much'
          : slideCompared(s.id, one, two)
    if (found === 'too much') return undefined
    changes.push(...found)
  }
  return [...changes, ...sectionsCompared(before, after)]
}
function marginCompared(named: ReadonlySet<string>, role: Role, before: DeckReader, after: DeckReader): MarginChange {
  const change = <Kept extends StoredMargin[(typeof parts)[number]][number]>(
    old: readonly Kept[],
    now: readonly Kept[],
  ): readonly { readonly id: Kept['id']; readonly to: Kept | null }[] => {
    const was = new Map(old.map((x) => [x.id, x])),
      is = new Map(now.map((x) => [x.id, x]))
    return [...new Set([...was.keys(), ...is.keys()])].flatMap((id) => {
      const one = was.get(id),
        two = is.get(id)
      if (one === two && !named.has(one?.at.split('/')[0] ?? '')) return []
      const seen = one !== undefined && isShownPlace(before, one.at) ? one : undefined,
        sees = two !== undefined && isShownPlace(after, two.at) ? two : undefined
      return JSON.stringify(seen) === JSON.stringify(sees) ? [] : [{ id, to: sees ?? null }]
    })
  }
  const links = change(before.margin.links, after.margin.links),
    sources = change(before.margin.sources, after.margin.sources),
    comments = role === 'viewer' ? [] : change(before.margin.comments, after.margin.comments)
  return {
    ...(comments.length === 0 ? {} : { comments }),
    ...(links.length === 0 ? {} : { links }),
    ...(sources.length === 0 ? {} : { sources }),
  }
}

export function seenChanges(recorded: Recorded, role: Role, after: DeckReader): Recorded | 'open it again' {
  const changes: DeckChange[] = []
  for (const edit of [...recorded.edits, ...recorded.undo]) {
    const read = inMargin.has(edit.edit) ? undefined : readAs(DeckChanges, edit.recorded)
    if (read !== undefined && Result.isFailure(read)) return again
    changes.push(...(read?.success.changes ?? []))
  }
  const before = beforeIt(after, recorded.undo),
    named = before === undefined ? undefined : slidesNamed(changes, before, after),
    shown = before === undefined || named === undefined ? undefined : deckCompared(named, before, after)
  if (before === undefined || named === undefined || shown === undefined) return again
  const margin = marginCompared(named, role, before, after),
    edits: readonly StoredEdit[] = [
      ...(shown.length === 0 ? [] : [{ edit: 'putBack', version: 1, recorded: { changes: shown } }]),
      ...(Object.keys(margin).length === 0 ? [] : [{ edit: 'putMarginBack', version: 1, recorded: margin }]),
    ]
  return frozen({
    ...recorded,
    edits,
    undo: [],
    touched:
      edits.length === 0
        ? []
        : recorded.touched.filter(
            (t) => !('writes' in t || 'uses' in t) || isForAll('writes' in t ? t.writes : t.uses, role, before, after),
          ),
    resultsBefore: undefined,
  })
}
function isForAll(place: string, role: Role, before: DeckReader, after: DeckReader): boolean {
  const [slide = '', shape] = place.split('/')
  if (slide === 'comments') return role !== 'viewer'
  if (slide === 'part' || shape === 'notes') return false
  return (
    shape === undefined ||
    !shape.startsWith('s_') ||
    [before, after].some((deck) => isShownPlace(deck, `${slide}/${shape}`))
  )
}
