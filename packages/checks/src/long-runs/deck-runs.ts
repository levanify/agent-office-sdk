import { readDeck, saveSnapshot } from '@office/deck'
import { markedDeck } from '../decks/chain-rules.ts'
import { nextEdit, numbersTimes } from '../decks/random-edits.ts'
import { runDeckChain, runTakenBack, runTwoOnADeck, withCutPictures, type DeckRan } from '../decks/run-chain.ts'
import type { LongRun, Ran } from './frame.ts'
import { OfficeFiles } from './office-files.ts'
import type { Turns } from './turns.ts'

type Runs = (turns: Turns, length: number, start: Uint8Array) => DeckRan
const told = ({ wrong, done, refused }: DeckRan): Ran => ({ wrong, counts: { done, refused } })
const ours = (runs: Runs) => (): { readonly play: (turns: Turns, chain: { readonly length: number }) => Ran } => {
  const start = markedDeck()
  return { play: (turns, { length }) => told(runs(turns, length, start)) }
}
const office =
  (runs: Runs) =>
  (): { readonly play: (turns: Turns, chain: { readonly seed: number; readonly length: number }) => Ran } => {
    const files = new OfficeFiles('pptx', (bytes, title) => {
      const { deck } = readDeck(bytes, title)
      return deck.slides.length === 0 ? undefined : saveSnapshot(deck)
    })
    return {
      play: (turns, { seed, length }) => {
        const { name, opened } = files.for(seed)
        turns.say(name)
        return told(runs(turns, length, opened))
      },
    }
  }
export const deckRuns = {
  'deck-one': {
    proves: 'D06',
    says: 'Chains of slide edits. Each step is saved, checked, opened again, undone and redone, and a viewer follows along',
    length: 22,
    numbers: numbersTimes(7_919),
    opens: ours(runDeckChain),
  },
  'deck-two': {
    proves: 'E03',
    says: 'Two people change one deck at the same moment, in both orders',
    length: 14,
    numbers: numbersTimes(104_729),
    opens: ours(runTwoOnADeck),
  },
  'deck-earlier': {
    proves: 'E08',
    says: 'An earlier change to a deck is taken back, and what others did since stays',
    length: 16,
    numbers: numbersTimes(15_485_863),
    opens: ours(runTakenBack),
  },
  'deck-office': {
    proves: 'D06',
    says: 'The chains of one author on public decks that PowerPoint made',
    length: 12,
    numbers: numbersTimes(6_700_417),
    opens: office((turns, length, start) => runDeckChain(turns, length, start, nextEdit, withCutPictures)),
  },
} as const satisfies Readonly<Record<string, LongRun>>
