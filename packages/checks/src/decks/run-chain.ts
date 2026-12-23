import { isRefusal } from '@office/core'
import { changeFor, differences, openSnapshot, read, snapshotFor, type DeckReader } from '@office/deck'
import type { Turns } from '../long-runs/turns.ts'
import { FaultsSince, leaked } from './chain-rules.ts'
import { Dice, nextEdit } from './random-edits.ts'
import {
  asFile,
  idsAndNames,
  marginOf,
  onItsSlides,
  onSavedSlides,
  reopened,
  TryDeck,
  type LinkedNumber,
} from './try-deck.ts'
import { bothOrders, withoutTheFirst } from './two-authors.ts'

type Next = typeof nextEdit
export interface DeckRan {
  readonly done: number
  readonly refused: number
  readonly wrong: string | undefined
}
const textWithout =
  (...left: readonly string[]) =>
  (file: TryDeck): string =>
    JSON.stringify(
      read(file.deck, { what: 'content', place: undefined, after: undefined, limit: 10_000, role: 'viewer' }),
      (key, value: unknown) => (left.includes(key) ? undefined : value),
    )
const textOf = textWithout('marks'),
  textBesidePictures = textWithout('marks', 'picture')
export function withCutPictures(file: TryDeck): TryDeck {
  const copy = new TryDeck(snapshotFor(file.deck, 'viewer'))
  return textBesidePictures(copy) === textBesidePictures(file) ? copy : file
}
const same = (a: Uint8Array, b: Uint8Array): boolean => Buffer.compare(a, b) === 0,
  text = (value: unknown): string => JSON.stringify(value)
const numberAt = (step: number): LinkedNumber => ({ number: step, shown: `${step}.0`, mark: `q|${step}` })

const holdsTheSame = (a: DeckReader, b: DeckReader): boolean =>
  text(marginOf(a)) === text(marginOf(b)) &&
  (text(onItsSlides(a)) === text(onItsSlides(b)) || text(onSavedSlides(a)) === text(onSavedSlides(b)))

function readNotes(file: TryDeck): void {
  for (const { path, id } of file.deck.slides) {
    const change =
      file.deck.related(path, 'notesSlide') === undefined
        ? undefined
        : file.tries({ edit: 'setNotes', slide: id, text: 'read' })
    if (change !== undefined && !isRefusal(change)) file.shared.takeBack(change)
  }
}
export function runDeckChain(
  turns: Turns,
  length: number,
  start: Uint8Array,
  next: Next = nextEdit,
  asViewed = (file: TryDeck): TryDeck => file,
): DeckRan {
  const dice = new Dice(turns.next),
    linked = { ...numberAt(5) },
    file = new TryDeck(start, { linked }),
    viewer = { file: new TryDeck(snapshotFor(openSnapshot(start), 'viewer')) },
    since = new FaultsSince(file.deck)
  let done = 0,
    refused = 0
  const wrong = (why: string): DeckRan => ({ done, refused, wrong: why })
  readNotes(file)
  for (const step of turns.steps(length)) {
    Object.assign(linked, numberAt(step))
    const before = file.save(),
      slides = file.deck.slides,
      asked = next(file, dice)
    turns.say(text(asked))
    const change = file.tries(asked),
      after = file.save()
    if (isRefusal(change)) {
      refused++
      if (!same(after, before)) return wrong('A refused edit changed the deck')
      continue
    }
    done++
    file.shared.takeBack(change)
    if (!same(file.save(), before)) return wrong('Undo gave something else')
    file.shared.replay(change)
    if (!same(file.save(), after)) return wrong('Redo gave something else')
    if (leaked(change, file.deck)) return wrong('The change tells a viewer hidden words')
    since.follow(asked, change, slides, file.deck.slides)
    const faults = since.in(file.deck),
      again = reopened(file.deck),
      unlike = differences(file.deck, openSnapshot(after)),
      seen = changeFor(change, 'viewer', file.deck)
    if (faults.length > 0) return wrong(`The deck has faults: ${faults.slice(0, 3).join('. ')}`)
    if (idsAndNames(again) !== idsAndNames(file.deck))
      return wrong(
        `Saved and opened again, the shapes are others: ${idsAndNames(file.deck)} became ${idsAndNames(again)}`,
      )
    if (!same(asFile(again), asFile(file.deck))) return wrong('Saved, opened and saved again, the file is another')
    if (unlike.length > 0) return wrong(`A snapshot opens as another deck: ${text(unlike.slice(0, 3))}`)
    if (seen === 'open it again') viewer.file = new TryDeck(snapshotFor(file.deck, 'viewer'))
    else viewer.file.shared.replay(seen)
    if (textOf(viewer.file) !== textOf(asViewed(file))) return wrong('A viewer who follows along reads something else')
  }
  return { done, refused, wrong: undefined }
}

export function runTwoOnADeck(turns: Turns, length: number, start: Uint8Array, next: Next = nextEdit): DeckRan {
  const dice = new Dice(turns.next),
    linked = numberAt(7),
    file = new TryDeck(start, { linked }),
    since = new FaultsSince(file.deck)
  let done = 0,
    refused = 0
  for (const _ of turns.steps(length)) {
    const ann = Array.from({ length: 1 + dice.to(2) }, () => next(file, dice)),
      ben = next(file, dice)
    turns.say(text([ann, ben]))
    const both = bothOrders(file.save(), ann, [ben], linked)
    if (isRefusal(both) || both.clash) refused++
    else {
      done++
      const faults = both.ended.flatMap((ended) => (isRefusal(ended) ? [] : since.in(ended)))
      if (!both.same) return { done, refused, wrong: 'Two orders end in two decks' }
      if (faults.length > 0) return { done, refused, wrong: `The deck has faults: ${faults.slice(0, 3).join('. ')}` }
    }
    if (dice.to(2) === 0) file.tries(ben)
  }
  return { done, refused, wrong: undefined }
}

export function runTakenBack(turns: Turns, length: number, start: Uint8Array, next: Next = nextEdit): DeckRan {
  const dice = new Dice(turns.next),
    linked = numberAt(9),
    file = new TryDeck(start, { linked }),
    since = new FaultsSince(file.deck)
  let done = 0,
    refused = 0
  for (const step of turns.steps(length)) {
    const from = file.save(),
      asked = next(file, dice),
      both = withoutTheFirst(
        from,
        asked,
        (ben) => next(ben, dice),
        (told) => {
          turns.say(text(told))
        },
        { linked, names: [`ann${step}`, `ben${step}`] },
      )
    if (both === undefined) {
      refused++
      continue
    }
    done++
    const { left, alone } = both,
      faults = since.in(left),
      wrong = (why: string): DeckRan => ({ done, refused, wrong: why })
    if (isRefusal(alone)) return wrong(`What the other did since does not stand alone: ${alone.message}`)
    if (faults.length > 0) return wrong(`The deck has faults: ${faults.slice(0, 3).join('. ')}`)
    if (!holdsTheSame(left, alone)) return wrong('Taking back the first leaves something else than the second alone')
    if (dice.to(2) === 0) file.tries(asked)
  }
  return { done, refused, wrong: undefined }
}
