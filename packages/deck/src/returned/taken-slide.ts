import { Schema } from 'effect'
import { skippedSlide } from '../model/slide-visibility.ts'
import { UserText } from '@office/core'
import { at, child, element, elementsOf, everyElement, mapElements, type Element } from '@office/ooxml'
import type { DeckChange } from '../model/changes.ts'
import type { ShapeId } from '../model/ids.ts'
import { notesShape } from '../model/note-paragraphs.ts'
import { notesChanges, notesOf } from '../model/notes.ts'
import { keptXml } from '../model/parts.ts'
import { readSlidePiece, type SlidePiece } from '../model/pieces.ts'
import { fillIn, readFill } from '../model/read-fill.ts'
import { kindOfRelation, relationTypes } from '../model/relations.ts'
import { everyShape, type Seated } from '../model/shape-tree.ts'
import type { SlideEntry } from '../model/slides.ts'
import type { PairedSlide } from './paired-slides.ts'
import { alike, isRewritten, sameMeaning, valueAt } from './same-meaning.ts'
import { isFooter, type SeenSlide } from './seen-slide.ts'
import { layoutFor } from './taken-design.ts'
import { looksMoved, movedPlaces, type PlacePair } from './taken-positions.ts'
import { ShapeTaking, type Upload } from './taken-shape.ts'
import { takenStructure } from './taken-structure.ts'
import { overMaybe } from './three-way.ts'

export interface SlideToTake {
  readonly entry: SlideEntry
  readonly pair: PairedSlide
  readonly came: SeenSlide
  readonly idOf: ReadonlyMap<string, ShapeId>
  readonly leaving: ReadonlySet<ShapeId>
}
const withoutTimeIds = (timing: Element): Element =>
  mapElements(timing, (e) =>
    e.name === 'p:cTn' && 'id' in e.attributes
      ? { ...e, attributes: Object.fromEntries(Object.entries(e.attributes).filter(([name]) => name !== 'id')) }
      : e,
  )
interface Act {
  readonly kind: string | undefined
  readonly preset: string | undefined
  readonly shape: string | undefined
}
const actsIn = (timing: Element): readonly Act[] =>
  [...everyElement(timing)].flatMap((e) =>
    e.name === 'p:cTn' && e.attributes['presetClass'] !== undefined
      ? [
          {
            kind: e.attributes['presetClass'],
            preset: e.attributes['presetID'],
            shape: [...everyElement(e)].find((t) => t.name === 'p:spTgt')?.attributes['spid'],
          },
        ]
      : [],
  )
const sameActs = (gave: readonly Act[], came: readonly Act[]): boolean =>
  gave.length === came.length &&
  gave.every((a, i) => {
    const b = came[i]
    return (
      b !== undefined &&
      a.kind === b.kind &&
      (b.preset === undefined || a.preset === b.preset) &&
      (b.shape === undefined || b.shape === '-1' || a.shape === b.shape)
    )
  })
const transitionSays = (piece: Element): unknown => {
  const e = [...everyElement(piece)].find((x) => x.name === 'p:transition'),
    effect =
      e === undefined ? undefined : elementsOf(e).find((c) => c.name !== 'p:extLst' && c.name !== 'p:sndAc')?.name
  return e === undefined ||
    (effect === undefined && e.attributes['advTm'] === undefined && valueAt(e, 'advClick') === '1')
    ? 'none'
    : [effect, e.attributes['advTm'], valueAt(e, 'advClick')]
}
const background = ({ tree, palette }: SeenSlide): unknown => {
  const bg = at(tree, 'p:cSld', 'p:bg'),
    fill = fillIn(child(bg, 'p:bgPr'))
  return bg === undefined ? undefined : fill === undefined ? child(bg, 'p:bgRef')?.attributes : readFill(fill, palette)
}

export function takenSlide(upload: Upload, { entry, pair, came, idOf, leaving }: SlideToTake): void {
  const { taking, precision, program } = upload,
    { gave } = pair,
    seatIn = (tree: Element): ReadonlyMap<ShapeId, Seated> => new Map(everyShape(tree).map((s) => [s.id, s])),
    seats = { gave: seatIn(gave.tree), came: seatIn(came.tree) },
    places = new Map<ShapeId, PlacePair>(),
    gone = new Set<ShapeId>()
  for (const shape of pair.shapes) {
    const was = shape.from ?? gave,
      old = shape.from === undefined ? seats.gave.get(shape.gave.id) : seatIn(shape.from.tree).get(shape.gave.id),
      next = shape.came === undefined ? undefined : seats.came.get(shape.id)
    if (old !== undefined && next !== undefined)
      places.set(shape.id, { id: shape.id, gave: { on: was, seat: old }, came: { on: came, seat: next } })
    else if (program.keepsItAll || (shape.gave.listed.kind !== 'any' && !isFooter(shape.gave.view.element)))
      gone.add(shape.id)
    else
      taking.note(
        `"${shape.gave.view.name}" is not in the file that came back. ${program.name} does not always keep it, so it was left as it was here`,
      )
  }
  takenLayout(upload, entry, pair)
  takenStructure(upload, { slide: entry, came: came.tree, root: came.around.slide, gone, pairs: places, leaving })
  const raw = new Map([...idOf].map(([seen, id]) => [id, seen])),
    takes = new ShapeTaking(upload),
    tree = (): Element => taking.work.tree(entry.path) ?? pair.mine
  for (const changes of movedPlaces(
    entry.id,
    tree(),
    [...places.values()].filter((p) => everyShape(tree()).some((s) => s.id === p.id)),
    precision,
  ))
    taking.put('setPosition', changes, 'a shape')
  for (const shape of pair.shapes) {
    const place = places.get(shape.id),
      seen = raw.get(shape.id),
      view = pair.came.shapes.find((s) => s.id === seen)
    if (place !== undefined && view !== undefined)
      takes.take({
        slide: entry.id,
        id: shape.id,
        name: shape.gave.view.name,
        gave: { on: place.gave.on, shape: place.gave.seat.element, id: shape.gave.id },
        came: { on: came, shape: place.came.seat.element, id: view.id },
      })
  }
  takenPieces(upload, entry, gave, came)
  takenNotes(upload, entry, pair)
  const changed = (id: ShapeId): boolean => {
    const p = places.get(id)
    return p === undefined || !sameMeaning(p.gave.seat.element, p.came.seat.element) || looksMoved(p, precision)
  }
  for (const group of pair.twins) if (group.some(changed)) for (const id of group) taking.twin(`${entry.id}/${id}`)
}
function takenPieces(
  { taking, precision, parts, program }: Upload,
  slide: SlideEntry,
  gave: SeenSlide,
  came: SeenSlide,
): void {
  const piece = (name: SlidePiece) => {
    const was = readSlidePiece(gave.tree, name)
    return { gave: was, came: parts.resembling(readSlidePiece(came.tree, name), was) }
  }
  const put = (edit: 'setSlide' | 'setBackground' | 'putBack', name: SlidePiece, next: Element): void => {
    const brought = parts.bring(next)
    taking.put(
      edit,
      [...brought.changes, { kind: 'slidePiece', slide: slide.id, piece: name, xml: keptXml(brought.tree) }],
      'a slide',
    )
  }
  const shown = piece('shown'),
    bg = piece('background'),
    timing = piece('timing'),
    transition = piece('transition')
  if (skippedSlide(shown.gave) !== skippedSlide(shown.came))
    put('setSlide', 'shown', element('piece', { show: skippedSlide(shown.came) ? '0' : undefined }))
  if (
    !sameMeaning(bg.gave, bg.came) &&
    !alike(background(gave), background(came), precision.by) &&
    (program.keepsItAll || background(came) !== undefined)
  )
    put('setBackground', 'background', bg.came)
  const effect = { gave: transitionSays(transition.gave), came: transitionSays(transition.came) }
  if (
    program.keepsItAll
      ? !sameMeaning(transition.gave, transition.came)
      : effect.came !== 'none' && !alike(effect.gave, effect.came, 0)
  )
    put('putBack', 'transition', transition.came)
  else if (!program.keepsItAll && effect.came === 'none' && effect.gave !== 'none')
    taking.note(
      `Slides lost their transition in the file from ${program.name}. It cannot keep every kind, so the transitions were left as they were here`,
    )
  const before = withoutTimeIds(timing.gave),
    after = withoutTimeIds(timing.came),
    acts = { gave: actsIn(before), came: actsIn(after) }
  if (
    program.keepsItAll
      ? !sameMeaning(before, after) &&
        acts.gave.length + acts.came.length + elementsOf(timing.gave).length + actsWithout(timing.came) > 0
      : !sameActs(acts.gave, acts.came)
  )
    put('putBack', 'timing', timing.came)
  if (!program.keepsItAll) return
  for (const name of ['name', 'colours'] as const) {
    const both = piece(name)
    if (!sameMeaning(both.gave, both.came)) put('putBack', name, both.came)
  }
  takenRest({ taking }, slide, gave.tree, came.tree)
}
const actsWithout = (timing: Element): number =>
  [...everyElement(timing)].filter(
    (e) =>
      e.name === 'p:bldLst' || e.name === 'p:video' || e.name === 'p:audio' || e.attributes['nodeType'] === 'mainSeq',
  ).length
function takenRest({ taking }: Pick<Upload, 'taking'>, slide: SlideEntry, gave: Element, came: Element): void {
  const rest = (tree: Element): Element => ({
      ...tree,
      attributes: Object.fromEntries(
        Object.entries(tree.attributes).filter(([name]) => name !== 'show' && !isRewritten(name)),
      ),
      children: [],
    }),
    now = taking.work.tree(slide.path)
  if (now === undefined || sameMeaning(rest(gave), rest(came))) return
  const next = overMaybe(rest(now), rest(gave), rest(came)),
    kept = Object.fromEntries(Object.entries(now.attributes).filter(([name]) => name === 'show' || isRewritten(name)))
  taking.put(
    'putBack',
    [{ kind: 'partXml', path: slide.path, xml: keptXml({ ...now, attributes: { ...kept, ...next?.attributes } }) }],
    'a slide',
  )
}
function takenLayout(upload: Upload, slide: SlideEntry, { gave, came }: PairedSlide): void {
  const { taking, program } = upload,
    name = ({ around }: SeenSlide): string | undefined => child(around.layout, 'p:cSld')?.attributes['name'],
    path = came.around.layoutPath,
    relation = taking.work.part(slide.path)?.relations.find((r) => kindOfRelation(r.type) === 'slideLayout')
  if (path === undefined || name(gave) === name(came) || relation === undefined) return
  const there = layoutFor(upload, path)
  if (there.changes.length > 0 && !program.keepsItAll) {
    taking.note(`A slide uses a layout that only the file from ${program.name} has. The slide kept its layout`)
    return
  }
  const changes: readonly DeckChange[] = [
    ...there.changes,
    {
      kind: 'relate',
      path: slide.path,
      relation: Schema.decodeUnknownSync(UserText)(relation.id),
      type: Schema.decodeUnknownSync(UserText)(relationTypes.layout),
      target: Schema.decodeUnknownSync(UserText)(there.path),
    },
  ]
  taking.put('setSlide', changes, 'the layout of a slide')
}
function takenNotes(
  { taking, gave: gaveDeck, came: cameDeck, program }: Upload,
  slide: SlideEntry,
  { gave, came }: PairedSlide,
): void {
  const old = notesOf(gaveDeck, gave.entry.path),
    now = notesOf(cameDeck, came.entry.path),
    mine = notesOf(taking.work, slide.path)
  if (old.trim() !== now.trim()) {
    if (mine.trim() !== old.trim())
      taking.note(
        `The notes that were written for a slide in Office were put below the notes it has here, because the file that was given out did not have those`,
      )
    taking.put(
      'setNotes',
      notesChanges(taking.work, slide.path, mine.trim() === old.trim() ? now : `${mine}\n${now}`, taking.context),
      'the notes of a slide',
    )
    return
  }
  const look = (deck: typeof gaveDeck, path: string): Element | undefined =>
    child(notesShape(deck.tree(deck.related(path, 'notesSlide') ?? '')), 'p:txBody')
  if (
    program.keepsItAll &&
    now !== '' &&
    !sameMeaning(look(gaveDeck, gave.entry.path), look(cameDeck, came.entry.path))
  )
    taking.note(
      'The look of the words in the notes of a slide was changed in Office. Only the words of notes are taken over',
    )
}
