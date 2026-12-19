import { isRefusal } from '@office/core'
import { describe, expect, it } from 'vitest'
import { Turns } from '../long-runs/turns.ts'
import { markedDeck } from './chain-rules.ts'
import { numbersTimes } from './random-edits.ts'
import { runDeckChain, runTakenBack, runTwoOnADeck } from './run-chain.ts'
import { asFile, TryDeck } from './try-deck.ts'

const start = markedDeck(), seeds = (count: number): readonly number[] => Array.from({ length: count }, (_, i) => i + 1)
describe('long chains of edits', () => {
  it.each(seeds(16))('D06 keeps the deck whole in chain %i, saved, opened, undone and redone at every step, and shows a viewer nothing hidden', (seed) => {
    const ran = runDeckChain(new Turns(seed, numbersTimes(7_919)(seed)), 22, start)
    expect(ran.wrong).toBeUndefined()
    expect(ran.done).toBeGreaterThan(8)
  }, 180_000)
  it.each(seeds(10))('E03 ends in one file, or notices it, when two people change the same deck in pair %i', (seed) => {
    const ran = runTwoOnADeck(new Turns(seed, numbersTimes(104_729)(seed)), 14, start)
    expect(ran.wrong).toBeUndefined()
    expect(ran.done).toBeGreaterThan(0)
  }, 180_000)
  it.each(seeds(8))("E08 takes back one person's work and leaves what others did since, or notices it, in chain %i", (seed) => {
    const ran = runTakenBack(new Turns(seed, numbersTimes(15_485_863)(seed)), 16, start)
    expect(ran.wrong).toBeUndefined()
    expect(ran.done).toBeGreaterThan(0)
  }, 180_000)
  it.each(['', 'Net <x> & y', 'One\nTwo'])('D06 saves the same file again when the first change of the notes to %j is taken back', (text) => {
    const file = new TryDeck(start), before = asFile(file.deck), change = file.tries({ edit: 'setNotes', slide: 'Slide 1', text })
    if (isRefusal(change)) throw new Error(change.message)
    expect(Buffer.compare(asFile(file.deck), before)).not.toBe(0)
    file.shared.takeBack(change)
    expect(Buffer.compare(asFile(file.deck), before)).toBe(0)
  })
})
