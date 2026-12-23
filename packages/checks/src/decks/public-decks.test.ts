import { isRefusal } from '@office/core'
import { notesOf, readDeck, writeDeck } from '@office/deck'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { numbersIn, publicDecks, slidesIn, targetsIn, timingIn, transitionsIn, wordsIn } from './public-decks.ts'
import { asFile, TryDeck } from './try-deck.ts'

const decks = publicDecks(),
  written = ({ deck }: TryDeck): Uint8Array => writeDeck(deck).bytes
describe('public decks that other programs made', () => {
  it('D11 F05 keep notes, transitions and animations while a text on the same slide changes [cap:SL-57] [cap:SL-58] [cap:SL-59]', () => {
    const wrong: string[] = [],
      seen = { notes: 0, transitions: 0, animations: 0 }
    for (const { name, snapshot, deck } of decks) {
      const before = slidesIn(asFile(deck), deck),
        notes = deck.slides.map((s) => notesOf(deck, s.path)),
        file = new TryDeck(snapshot)
      const kept = before.flatMap((xml, i) =>
        notes[i] !== '' || transitionsIn(xml) !== '' || timingIn(xml) !== '' ? [i] : [],
      )
      const changed = kept.filter((i) => {
        const holder = file.shapes(i + 1).find((s) => s.kind === 'text' || s.kind === 'shape')
        return (
          holder !== undefined &&
          !isRefusal(file.tries({ edit: 'setText', at: `Slide ${i + 1}/${holder.id}`, text: 'Typed here' }))
        )
      })
      if (changed.length === 0) continue
      const bytes = written(file),
        again = readDeck(bytes).deck,
        after = slidesIn(bytes, again)
      for (const i of changed) {
        const [was = '', now = ''] = [before[i], after[i]]
        if (!wordsIn(now).includes('Typed here')) wrong.push(`${name} slide ${i + 1} text`)
        if (notesOf(again, again.slides[i]?.path ?? '') !== notes[i]) wrong.push(`${name} slide ${i + 1} notes`)
        if (transitionsIn(now) !== transitionsIn(was)) wrong.push(`${name} slide ${i + 1} transition`)
        if (timingIn(now) !== timingIn(was)) wrong.push(`${name} slide ${i + 1} animation`)
        seen.notes += notes[i] === '' ? 0 : 1
        seen.transitions += transitionsIn(was) === '' ? 0 : 1
        seen.animations += timingIn(was) === '' ? 0 : 1
      }
    }
    expect(wrong).toEqual([])
    expect(seen.notes).toBeGreaterThanOrEqual(60)
    expect(seen.transitions).toBeGreaterThanOrEqual(200)
    expect(seen.animations).toBeGreaterThanOrEqual(350)
  }, 300_000)
  it('D11 lose only the steps of an animated object that is deleted, and undo brings them back [cap:SL-59]', () => {
    const wrong: string[] = []
    let removed = 0
    for (const { name, snapshot, deck } of decks) {
      const bytes = asFile(deck),
        original = OfficePackage.open(bytes)
      for (const [i, xml] of slidesIn(bytes, deck).entries()) {
        const targets = targetsIn(xml),
          file = new TryDeck(snapshot),
          animated = file
            .shapes(i + 1)
            .find((s) =>
              targets.includes(
                /"p:cNvPr","attributes":\{[^}]*?"id":"(\w+)"/.exec(JSON.stringify(s.element))?.[1] ?? '',
              ),
            )
        if (animated === undefined) continue
        const done = file.tries({ edit: 'deleteShapes', shapes: [`Slide ${i + 1}/${animated.id}`] })
        if (isRefusal(done)) continue
        removed++
        const saved = written(file),
          now = slidesIn(saved, file.deck)[i] ?? '',
          there = numbersIn(now),
          gone = new Set([...numbersIn(xml)].filter((id) => !there.has(id)))
        if (gone.size === 0) wrong.push(`${name} slide ${i + 1} kept the object`)
        if (targetsIn(now).join() !== targets.filter((id) => !gone.has(id)).join())
          wrong.push(`${name} slide ${i + 1} animation`)
        if (checkPackage(OfficePackage.open(saved), original).length > 0) wrong.push(`${name} slide ${i + 1} faults`)
        file.shared.takeBack(done)
        if (timingIn(slidesIn(written(file), file.deck)[i] ?? '') !== timingIn(xml))
          wrong.push(`${name} slide ${i + 1} undo`)
      }
    }
    expect(wrong).toEqual([])
    expect(removed).toBeGreaterThanOrEqual(50)
  }, 300_000)
})
