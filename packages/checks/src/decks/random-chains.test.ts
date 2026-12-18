import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { changeFor, deck as type, differences, openSnapshot, read, snapshotFor } from '@office/deck'
import { asFile, filled, idsAndNames, reopened, TryDeck, type Asked } from './try-deck.ts'

const start = filled().save(), texts = ['EBITDA', 'up 12%', 'a\tb', 'x\ny', '', 'Net <x> & y', '\u6536\u76CA', '\u{1F600}']
class Dice {
  #seed: number
  constructor(seed: number) { this.#seed = seed }
  next(): number { this.#seed = (Math.imul(this.#seed, 1_664_525) + 1_013_904_223) >>> 0; return this.#seed / 4_294_967_296 }
  to(most: number): number { return Math.floor(this.next() * most) }
  one<T>(all: readonly [T, ...(readonly T[])]): T { return all[this.to(all.length)] ?? all[0] }
}
function nextEdit(file: TryDeck, dice: Dice): Asked {
  const { deck } = file, count = deck.slides.length
  if (count === 0) return { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'x' }
  const number = dice.to(count) + 1, slide = `Slide ${number}`, entry = deck.slides[number - 1], shapes = file.shapes(number), text = dice.one(['', ...texts])
  const general: readonly [Asked, ...(readonly Asked[])] = [
    { edit: 'addSlide', layout: dice.one(['Title Only', 'Two Content', 'Blank']), where: dice.one<unknown>(['start', { after: slide }]), notes: text }, { edit: 'duplicateSlide', slide }, { edit: 'deleteSlides', slides: [slide] }, { edit: 'moveSlides', slides: [slide], where: 'start' },
    { edit: 'setNotes', slide, text }, { edit: 'setSlide', slide, hidden: dice.to(2) === 0, section: dice.one(['A', 'B', null]) }, { edit: 'setFooter', number: true, text: 'f' }, { edit: 'addShape', slide, kind: dice.one(['text', 'rect', 'line']), position: { x: dice.to(500), y: 10, width: 90, height: 40 }, text },
    { edit: 'addPicture', at: slide, upload: 'u_logo', description: 'Logo' }, { edit: 'addTable', slide, position: { x: 1, y: 1, width: 300 }, content: [['a', '1'], ['b', '2']] }, { edit: 'replaceText', find: 'e', replacement: text },
  ]
  const shape = shapes[dice.to(shapes.length)], at = `${entry?.id ?? ''}/${shape?.id ?? ''}`
  if (shape === undefined || dice.to(3) === 0) return dice.one(general)
  if (shape.kind === 'table') return dice.one<Asked>([{ edit: 'insertTableRows', table: at, before: 1 }, { edit: 'deleteTableColumns', table: at, columns: [1] }, { edit: 'mergeTableCells', table: at, cells: 'A1:B1', merge: true }, { edit: 'setTableCells', table: at, cells: 'A1', content: [[text]] }, { edit: 'setText', at: `${at}/A1`, text }])
  return dice.one<Asked>([
    { edit: 'setText', at, text }, { edit: 'setTextStyle', at, style: { bold: true, size: 9 + dice.to(30) } }, { edit: 'setParagraphStyle', at, style: { align: 'right', level: 2 } }, { edit: 'setPosition', shapes: [at], moveX: 5, width: 20 + dice.to(300) }, { edit: 'setShapeStyle', shapes: [at], look: { fill: '#336699' } },
    { edit: 'copyShapes', shapes: [at], to: slide }, { edit: 'deleteShapes', shapes: [at] }, { edit: 'arrangeShapes', shapes: [at], order: 'back' }, { edit: 'groupShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), group: true }, { edit: 'addComment', at, text: 'Why?' }, { edit: 'linkTo', at, artifact: 'a_1', address: 'A!B1' },
  ])
}
function wellFormed(asked: Asked): Asked {
  const { edit, ...input } = asked
  type.edits.find((e) => e.name === edit)?.input.parse(input)
  return asked
}
const textOf = (file: TryDeck): string => JSON.stringify(read(file.deck, { what: 'content', place: undefined, after: undefined, limit: 10_000, role: 'viewer' }), (key, value: unknown) => (key === 'marks' ? undefined : value))

describe('long chains of edits', () => {
  for (let seed = 1; seed <= 24; seed++) it(`D06 keeps the deck whole in chain ${seed}, undone and redone at every step`, () => {
    const dice = new Dice(seed * 7_919), file = new TryDeck(start, { linked: { number: 5, shown: '5.0', mark: 'q|one' } }), viewer = { file: new TryDeck(snapshotFor(openSnapshot(start), 'viewer')) }
    let done = 0
    for (let step = 0; step < 30; step++) {
      const before = file.save(), asked = wellFormed(nextEdit(file, dice)), change = file.tries(asked), after = file.save()
      if (isRefusal(change)) { expect(after).toEqual(before); continue }
      done++
      file.shared.takeBack(change)
      expect(file.save()).toEqual(before)
      file.shared.replay(change)
      expect(file.save()).toEqual(after)
      if (step % 5 === 0) { const again = reopened(file.deck); expect([idsAndNames(again), asFile(again)]).toEqual([idsAndNames(file.deck), asFile(file.deck)]) }
      expect(differences(file.deck, openSnapshot(after))).toEqual([])
      const seen = changeFor(change, 'viewer', file.deck)
      if (seen === 'open it again') viewer.file = new TryDeck(snapshotFor(file.deck, 'viewer'))
      else viewer.file.shared.replay(seen)
      expect(textOf(viewer.file)).toBe(textOf(file))
    }
    expect(done).toBeGreaterThan(15)
  })
})
