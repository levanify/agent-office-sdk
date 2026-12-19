import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { changeFor, deck as type, differences, openSnapshot, read, snapshotFor } from '@office/deck'
import { leaked, markedDeck, secret, wrongIn } from './chain-rules.ts'
import { bothOrders } from './two-authors.ts'
import { asFile, idsAndNames, onItsSlides, reopened, TryDeck, type Asked } from './try-deck.ts'

const start = markedDeck(), texts = ['EBITDA', 'up 12%', 'a\tb', 'x\ny', '', 'Net <x> & y', '\u6536\u76CA', '\u{1F600}', 'A\u{1F468}\u200D\u{1F469}Z', 'cafe\u0301']
class Dice {
  #seed: number
  constructor(seed: number) { this.#seed = seed }
  next(): number { this.#seed = (Math.imul(this.#seed, 1_664_525) + 1_013_904_223) >>> 0; return this.#seed / 4_294_967_296 }
  to(most: number): number { return Math.floor(this.next() * most) }
  one<T>(all: readonly [T, ...(readonly T[])]): T { return all[this.to(all.length)] ?? all[0] }
}
const mixed = (text: string): readonly unknown[] => [{ text }, { linked: { artifact: 'a_1', address: 'A!B1' } }, { text: ' and', style: { bold: true } }]
function nextEdit(file: TryDeck, dice: Dice): Asked {
  const { deck } = file, count = deck.slides.length
  if (count === 0) return { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'x' }
  const number = dice.to(count) + 1, slide = `Slide ${number}`, entry = deck.slides[number - 1], shapes = file.shapes(number), text = dice.one(['', ...texts])
  const general: readonly [Asked, ...(readonly Asked[])] = [
    { edit: 'addSlide', layout: dice.one(['Title Only', 'Two Content', 'Blank']), where: dice.one<unknown>(['start', { after: slide }]), notes: text }, { edit: 'duplicateSlide', slide }, { edit: 'duplicateSlide', slide: 'Slide 2' }, { edit: 'deleteSlides', slides: [slide] }, { edit: 'moveSlides', slides: [slide], where: 'start' },
    { edit: 'setNotes', slide, text }, { edit: 'setSlide', slide, hidden: dice.to(2) === 0, section: dice.one(['A', 'B', null]) }, { edit: 'setFooter', number: true, text: 'f' }, { edit: 'addShape', slide, kind: dice.one(['text', 'rect', 'line']), position: { x: dice.to(500), y: 10, width: 90, height: 40 }, text },
    { edit: 'addPicture', at: slide, upload: 'u_logo', description: 'Logo' }, { edit: 'addTable', slide, position: { x: 1, y: 1, width: 300 }, content: [['a', '1'], ['b', '2']] }, { edit: 'replaceText', find: 'e', replacement: text },
  ]
  const shape = shapes[dice.to(shapes.length)], at = `${entry?.id ?? ''}/${shape?.id ?? ''}`
  if (shape === undefined || dice.to(3) === 0) return dice.one(general)
  const from = dice.to(8), part = { from, to: from + dice.to(3) }, cell = dice.one(['A1', 'B1', 'A2', 'B2', 'C3'])
  if (shape.kind === 'table') return dice.one<Asked>([
    { edit: 'insertTableRows', table: at, before: 1 + dice.to(2) }, { edit: 'deleteTableRows', table: at, rows: [1 + dice.to(2)] }, { edit: 'deleteTableColumns', table: at, columns: [1] }, { edit: 'mergeTableCells', table: at, cells: dice.one(['A1:B1', 'A1:B2', 'B2:C3']), merge: dice.to(4) > 0 }, { edit: 'setTableCells', table: at, cells: 'A1', content: [[text]] },
    { edit: 'setText', at: `${at}/${cell}`, text }, { edit: 'setText', at: `${at}/${cell}`, text: mixed(text) }, { edit: 'setTableCells', table: at, cells: cell, style: { borders: { [dice.one(['top', 'bottom', 'left', 'right'])]: dice.one<unknown>(['none', { width: 2 }]) } } }, { edit: 'linkTo', at: `${at}/${cell}`, artifact: 'a_1', address: 'A!B1' }, { edit: 'linkTo', at: `${at}/${cell}`, artifact: 'a_1', address: 'A!B1' }, { edit: 'updateLinks', links: 'all' }, { edit: 'citeSource', at: `${at}/${cell}`, web: 'https://example.com/' },
  ])
  const unseen = shape.element.children.some((c) => typeof c !== 'string' && c.children.some((e) => typeof e !== 'string' && e.attributes['hidden'] === '1'))
  if (unseen) return dice.one<Asked>([{ edit: 'setText', at, text: `${secret} ${text}` }, { edit: 'addComment', at, text: secret }, { edit: 'citeSource', at, web: 'https://example.com/', quote: secret }, { edit: 'copyShapes', shapes: [at], to: slide }, { edit: 'copyShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), to: dice.one([slide, 'Slide 1']) }, { edit: 'arrangeShapes', shapes: [at], order: 'front' }, { edit: 'setPosition', shapes: [at], moveX: 5 }, { edit: 'deleteShapes', shapes: [at] }])
  return dice.one<Asked>([
    { edit: 'setText', at, text }, { edit: 'setText', at, text, part }, { edit: 'setText', at, text: mixed(text), part, linksMayGo: true }, { edit: 'setTextStyle', at, part, style: { italic: true } }, { edit: 'updateLinks', links: 'all' }, { edit: 'setTextStyle', at, style: { bold: true, size: 9 + dice.to(30) } }, { edit: 'setParagraphStyle', at, style: { align: 'right', level: 2 } }, { edit: 'setPosition', shapes: [at], moveX: 5, width: 20 + dice.to(300) }, { edit: 'setShapeStyle', shapes: [at], look: { fill: '#336699' } },
    { edit: 'copyShapes', shapes: [at], to: slide }, { edit: 'copyShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), to: dice.one([slide, 'Slide 1']) }, { edit: 'deleteShapes', shapes: [at] }, { edit: 'arrangeShapes', shapes: [at], order: 'back' }, { edit: 'groupShapes', shapes: shapes.map((s) => `${entry?.id ?? ''}/${s.id}`), group: true }, { edit: 'addComment', at, text: 'Why?' }, { edit: 'linkTo', at, artifact: 'a_1', address: 'A!B1' },
  ])
}
function wellFormed(asked: Asked): Asked {
  const { edit, ...input } = asked
  type.edits.find((e) => e.name === edit)?.input.parse(input)
  return asked
}
const textOf = (file: TryDeck): string => JSON.stringify(read(file.deck, { what: 'content', place: undefined, after: undefined, limit: 10_000, role: 'viewer' }), (key, value: unknown) => (key === 'marks' ? undefined : value))

describe('long chains of edits', () => {
  for (let seed = 1; seed <= 16; seed++) it(`D06 keeps the deck whole in chain ${seed}, undone and redone at every step, and shows a viewer nothing hidden`, () => {
    const dice = new Dice(seed * 7_919), linked = { number: 5, shown: '5.0', mark: 'q|one' }, file = new TryDeck(start, { linked }), viewer = { file: new TryDeck(snapshotFor(openSnapshot(start), 'viewer')) }
    let done = 0
    for (let step = 0; step < 22; step++) {
      linked.number = step; linked.shown = `${step}.0`; linked.mark = `q|${step}`
      const before = file.save(), asked = wellFormed(nextEdit(file, dice)), change = file.tries(asked), after = file.save()
      if (isRefusal(change)) { expect(after).toEqual(before); continue }
      done++
      file.shared.takeBack(change)
      expect(file.save()).toEqual(before)
      file.shared.replay(change)
      expect(file.save()).toEqual(after)
      expect([asked, leaked(change, file.deck), wrongIn(file.deck)]).toEqual([asked, false, []])
      if (step % 5 === 0) { const again = reopened(file.deck); expect([idsAndNames(again), asFile(again)]).toEqual([idsAndNames(file.deck), asFile(file.deck)]) }
      expect(differences(file.deck, openSnapshot(after))).toEqual([])
      const seen = changeFor(change, 'viewer', file.deck)
      if (seen === 'open it again') viewer.file = new TryDeck(snapshotFor(file.deck, 'viewer'))
      else viewer.file.shared.replay(seen)
      expect(textOf(viewer.file)).toBe(textOf(file))
    }
    expect(done).toBeGreaterThan(8)
  }, 180_000)
  for (let seed = 1; seed <= 10; seed++) it(`E03 ends in one file, or notices it, when two people change the same deck in pair ${seed}`, () => {
    const dice = new Dice(seed * 104_729), linked = { number: 7, shown: '7.0', mark: 'q|two' }, file = new TryDeck(start, { linked })
    let apart = 0
    for (let step = 0; step < 14; step++) {
      const ann = Array.from({ length: 1 + dice.to(2) }, () => wellFormed(nextEdit(file, dice))), ben = wellFormed(nextEdit(file, dice)), both = bothOrders(file.save(), ann, [ben], linked)
      if (!isRefusal(both) && !both.clash) {
        apart++
        expect([ann, ben, both.same]).toEqual([ann, ben, true])
        for (const ended of both.ended) if (!isRefusal(ended)) expect([ann, ben, wrongIn(ended)]).toEqual([ann, ben, []])
      }
      if (dice.to(2) === 0) file.tries(ben)
    }
    expect(apart).toBeGreaterThan(0)
  }, 180_000)
  for (let seed = 1; seed <= 8; seed++) it(`E08 takes back one person's work and leaves what others did since, or notices it, in chain ${seed}`, () => {
    const dice = new Dice(seed * 15_485_863), linked = { number: 9, shown: '9.0', mark: 'q|three' }, file = new TryDeck(start, { linked })
    let left = 0
    for (let step = 0; step < 16; step++) {
      const from = file.save(), ann = new TryDeck(from, { linked, names: `ann${step}` }), asked = wellFormed(nextEdit(file, dice)), first = ann.tries(asked)
      if (isRefusal(first)) continue
      const ben = new TryDeck(ann.save(), { linked, names: `ben${step}` }), since = wellFormed(nextEdit(ben, dice)), second = ben.tries(since), alone = new TryDeck(from)
      if (isRefusal(second)) continue
      const back = ben.shared.accept(first.undo, undefined, {}, 'undo')
      if ('refusal' in back || ben.shared.clashes(back.touched, second.touched)) continue
      left++
      const without = alone.shared.accept(second.edits, undefined)
      expect([asked, since, 'refusal' in without ? without.refusal.message : 'done', wrongIn(ben.deck)]).toEqual([asked, since, 'done', []])
      expect([asked, since, onItsSlides(ben.deck)]).toEqual([asked, since, onItsSlides(alone.deck)])
      if (dice.to(2) === 0) file.tries(asked)
    }
    expect(left).toBeGreaterThan(0)
  }, 180_000)
})
