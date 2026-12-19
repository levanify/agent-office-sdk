import { isRefusal } from '@office/core'
import { changeFor, differences, openSnapshot, read, snapshotFor } from '@office/deck'
import type { Turns } from '../long-runs/turns.ts'
import { leaked, wrongIn } from './chain-rules.ts'
import { Dice, nextEdit } from './random-edits.ts'
import { asFile, idsAndNames, onItsSlides, reopened, TryDeck, type LinkedNumber } from './try-deck.ts'
import { bothOrders } from './two-authors.ts'

export interface DeckRan { readonly done: number; readonly refused: number; readonly wrong: string | undefined }
const textOf = (file: TryDeck): string => JSON.stringify(read(file.deck, { what: 'content', place: undefined, after: undefined, limit: 10_000, role: 'viewer' }), (key, value: unknown) => (key === 'marks' ? undefined : value))
const same = (a: Uint8Array, b: Uint8Array): boolean => Buffer.compare(a, b) === 0, text = (value: unknown): string => JSON.stringify(value)
const numberAt = (step: number): LinkedNumber => ({ number: step, shown: `${step}.0`, mark: `q|${step}` })
const newFaults = (start: TryDeck): ((file: TryDeck['deck']) => readonly string[]) => { const before = new Set(wrongIn(start.deck)); return (deck) => wrongIn(deck).filter((fault) => !before.has(fault)) }

function readNotes(file: TryDeck): void {
  for (const { path, id } of file.deck.slides) {
    const change = file.deck.related(path, 'notesSlide') === undefined ? undefined : file.tries({ edit: 'setNotes', slide: id, text: 'read' })
    if (change !== undefined && !isRefusal(change)) file.shared.takeBack(change)
  }
}
export function runDeckChain(turns: Turns, length: number, start: Uint8Array): DeckRan {
  const dice = new Dice(turns.next), linked = { ...numberAt(5) }, file = new TryDeck(start, { linked }), viewer = { file: new TryDeck(snapshotFor(openSnapshot(start), 'viewer')) }, faultsOf = newFaults(file)
  let done = 0, refused = 0
  const wrong = (why: string): DeckRan => ({ done, refused, wrong: why })
  readNotes(file)
  for (const step of turns.steps(length)) {
    Object.assign(linked, numberAt(step))
    const before = file.save(), asked = nextEdit(file, dice)
    turns.say(text(asked))
    const change = file.tries(asked), after = file.save()
    if (isRefusal(change)) { refused++; if (!same(after, before)) return wrong('A refused edit changed the deck'); continue }
    done++
    file.shared.takeBack(change)
    if (!same(file.save(), before)) return wrong('Undo gave something else')
    file.shared.replay(change)
    if (!same(file.save(), after)) return wrong('Redo gave something else')
    if (leaked(change, file.deck)) return wrong('The change tells a viewer hidden words')
    const faults = faultsOf(file.deck), again = reopened(file.deck), unlike = differences(file.deck, openSnapshot(after)), seen = changeFor(change, 'viewer', file.deck)
    if (faults.length > 0) return wrong(`The deck has faults: ${faults.slice(0, 3).join('. ')}`)
    if (idsAndNames(again) !== idsAndNames(file.deck)) return wrong(`Saved and opened again, the shapes are others: ${idsAndNames(file.deck)} became ${idsAndNames(again)}`)
    if (!same(asFile(again), asFile(file.deck))) return wrong('Saved, opened and saved again, the file is another')
    if (unlike.length > 0) return wrong(`A snapshot opens as another deck: ${text(unlike.slice(0, 3))}`)
    if (seen === 'open it again') viewer.file = new TryDeck(snapshotFor(file.deck, 'viewer'))
    else viewer.file.shared.replay(seen)
    if (textOf(viewer.file) !== textOf(file)) return wrong('A viewer who follows along reads something else')
  }
  return { done, refused, wrong: undefined }
}

export function runTwoOnADeck(turns: Turns, length: number, start: Uint8Array): DeckRan {
  const dice = new Dice(turns.next), linked = numberAt(7), file = new TryDeck(start, { linked }), faultsOf = newFaults(file)
  let done = 0, refused = 0
  for (const _ of turns.steps(length)) {
    const ann = Array.from({ length: 1 + dice.to(2) }, () => nextEdit(file, dice)), ben = nextEdit(file, dice)
    turns.say(text([ann, ben]))
    const both = bothOrders(file.save(), ann, [ben], linked)
    if (isRefusal(both) || both.clash) refused++
    else {
      done++
      const faults = both.ended.flatMap((ended) => (isRefusal(ended) ? [] : faultsOf(ended)))
      if (!both.same) return { done, refused, wrong: 'Two orders end in two decks' }
      if (faults.length > 0) return { done, refused, wrong: `The deck has faults: ${faults.slice(0, 3).join('. ')}` }
    }
    if (dice.to(2) === 0) file.tries(ben)
  }
  return { done, refused, wrong: undefined }
}

export function runTakenBack(turns: Turns, length: number, start: Uint8Array): DeckRan {
  const dice = new Dice(turns.next), linked = numberAt(9), file = new TryDeck(start, { linked }), faultsOf = newFaults(file)
  let done = 0, refused = 0
  for (const step of turns.steps(length)) {
    const from = file.save(), ann = new TryDeck(from, { linked, names: `ann${step}` }), asked = nextEdit(file, dice), first = ann.tries(asked)
    if (isRefusal(first)) { refused++; continue }
    const ben = new TryDeck(ann.save(), { linked, names: `ben${step}` }), since = nextEdit(ben, dice), second = ben.tries(since), alone = new TryDeck(from)
    turns.say(text([asked, since]))
    if (isRefusal(second)) { refused++; continue }
    const back = ben.shared.accept(first.undo, undefined, {}, 'undo')
    if ('refusal' in back || ben.shared.clashes(back.touched, second.touched)) { refused++; continue }
    done++
    const without = alone.shared.accept(second.edits, undefined), faults = faultsOf(ben.deck), wrong = (why: string): DeckRan => ({ done, refused, wrong: why })
    if ('refusal' in without) return wrong(`What the other did since does not stand alone: ${without.refusal.message}`)
    if (faults.length > 0) return wrong(`The deck has faults: ${faults.slice(0, 3).join('. ')}`)
    if (text(onItsSlides(ben.deck)) !== text(onItsSlides(alone.deck))) return wrong('Taking back the first leaves something else than the second alone')
    if (dice.to(2) === 0) file.tries(asked)
  }
  return { done, refused, wrong: undefined }
}
