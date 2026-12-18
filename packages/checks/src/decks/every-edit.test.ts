import { describe, expect, it } from 'vitest'
import { deck, openSnapshot, saveSnapshot, writeDeck } from '@office/deck'
import { everyEdit } from './edit-cases.ts'
import { asFile, filled, idsAndNames, reopened, TryDeck } from './try-deck.ts'

const start = filled().save(), own = new Set(['setFinanceParts', 'updateLinks', 'removeLink', 'replyToComment', 'editComment', 'resolveComment', 'deleteComment'])
describe('every edit of a deck', () => {
  it('E01 has a case for each of them', () => {
    const tested = new Set(everyEdit.map((c) => c.edit))
    expect(deck.edits.map((e) => e.name).filter((name) => !tested.has(name) && !own.has(name))).toEqual([])
  })
  for (const { edit, proves, inputs } of everyEdit) for (const [i, input] of inputs.entries()) it(`${proves} ${edit} is done, undone to the same file, done again, saved, replayed and opened again (${i + 1})`, () => {
    const file = new TryDeck(start, { linked: { number: 48.2, shown: '48.2', mark: 'q/r_1|one' } }), copy = new TryDeck(start), before = asFile(file.deck)
    const change = file.does({ edit, ...input }), after = file.save(), saved = asFile(file.deck)
    expect(saved).not.toEqual(before)
    file.shared.takeBack(change)
    expect([file.save(), asFile(file.deck)]).toEqual([start, before])
    file.shared.replay(change)
    expect(file.save()).toEqual(after)
    copy.shared.replay(structuredClone(change))
    expect(copy.save()).toEqual(after)
    expect(saveSnapshot(openSnapshot(after))).toEqual(after)
    const again = reopened(file.deck)
    expect(idsAndNames(again)).toBe(idsAndNames(file.deck))
    expect(asFile(again)).toEqual(saved)
    expect(() => writeDeck(file.deck, { copy: 'clean' })).not.toThrow()
  })
})
