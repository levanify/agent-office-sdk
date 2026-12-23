import { snapshotFor } from '@office/deck'
import { expect, it } from 'vitest'
import { Turns } from '../long-runs/turns.ts'
import { markedDeck } from './chain-rules.ts'
import { newerEdit } from './newer-edits.ts'
import { numbersTimes } from './random-edits.ts'
import { runDeckChain, runTakenBack, runTwoOnADeck } from './run-chain.ts'
import { TryDeck } from './try-deck.ts'

const start = markedDeck(),
  asViewed = (file: TryDeck): TryDeck => new TryDeck(snapshotFor(file.deck, 'viewer')),
  seeds = [1, 2, 3, 4, 5, 6]
it.each(seeds)(
  'D06 keeps the deck whole through media, diagrams, paths, themes, sections and builds in chain %i [cap:SL-56]',
  (seed) => {
    const ran = runDeckChain(new Turns(seed, numbersTimes(7_919)(seed)), 14, start, newerEdit, asViewed)
    expect(ran.wrong).toBeUndefined()
    expect(ran.done).toBeGreaterThan(3)
  },
  180_000,
)
it.each(seeds)(
  'E03 ends in one file, or notices it, when two people use the newer slide edits in pair %i [cap:SL-56]',
  (seed) => {
    expect(runTwoOnADeck(new Turns(seed, numbersTimes(104_729)(seed)), 12, start, newerEdit).wrong).toBeUndefined()
  },
  180_000,
)
it.each(seeds)(
  'E08 takes back one of the newer slide edits and leaves what others did since in chain %i [cap:SL-56]',
  (seed) => {
    expect(runTakenBack(new Turns(seed, numbersTimes(15_485_863)(seed)), 12, start, newerEdit).wrong).toBeUndefined()
  },
  180_000,
)
