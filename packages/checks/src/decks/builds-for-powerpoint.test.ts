import { read, readDeck, saveSnapshot } from '@office/deck'
import { attribute, at, child, elementsOf, everyElement, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, filled, reopened, TryDeck } from './try-deck.ts'

const names = ['Title 1', 'Oval 2'].map((name) => 'Slide 3/' + name)
function mainSequence(book: TryDeck): Element {
  const tree = book.deck.tree(book.deck.slides[2]?.path ?? ''),
    main = (tree === undefined ? [] : [...everyElement(tree)]).find(
      (one) => one.name === 'p:seq' && attribute(child(one, 'p:cTn'), 'nodeType') === 'mainSeq',
    )
  if (main === undefined) throw new Error('Missing the main sequence')
  return main
}
const actsOf = (holder: Element | undefined): readonly Element[] => {
  const list = at(holder, 'p:cTn', 'p:childTnLst')
  return list === undefined ? [] : elementsOf(list)
}
const inside = (holder: Element | undefined) => actsOf(holder).filter((one) => one.name === 'p:par')
const delay = (par: Element | undefined) => attribute(at(par, 'p:cTn', 'p:stCondLst', 'p:cond'), 'delay')

function built() {
  const book = filled(),
    [title = '', oval = ''] = names
  book.does({
    edit: 'setBuilds',
    slide: 'Slide 3',
    builds: [
      { at: title, phase: 'entrance', durationMs: 500 },
      { at: oval, phase: 'emphasis', durationMs: 800, delayMs: 250 },
      { at: title, phase: 'exit', durationMs: 900, delayMs: 100 },
    ],
  })
  return { book, title, oval }
}
it('D11 F04 writes a step, a start and an effect for each build, because PowerPoint counts only effects at that depth [cap:SL-59]', () => {
  const { book } = built(),
    main = mainSequence(book),
    steps = inside(main)
  expect(steps).toHaveLength(1)
  const starts = inside(steps[0]),
    effects = starts.flatMap(inside)
  expect(starts.map(delay)).toEqual(['0', '500', '1550'])
  expect(effects.map(delay)).toEqual(['0', '250', '100'])
  expect(effects.map((one) => attribute(child(one, 'p:cTn'), 'presetClass'))).toEqual(['entr', 'emph', 'exit'])
  const visibility = effects.map((one) =>
    actsOf(one)
      .filter((act) => act.name === 'p:set')
      .map((act) => [
        attribute(at(act, 'p:to', 'p:strVal'), 'val'),
        attribute(at(act, 'p:cBhvr', 'p:cTn', 'p:stCondLst', 'p:cond'), 'delay'),
      ]),
  )
  expect(visibility).toEqual([[['visible', '0']], [], [['hidden', '899']]])
  const ids = [...everyElement(main)].filter((one) => one.name === 'p:cTn').map((one) => attribute(one, 'id'))
  expect(new Set(ids).size).toBe(ids.length)
})
it('D11 D06 keeps the remaining builds editable, and starts them in turn, after a shape between them is deleted [cap:SL-59] [cap:SL-39]', () => {
  const { book, title, oval } = built()
  book.does({ edit: 'deleteShapes', shapes: [oval] })
  const again = reopened(book.deck),
    result = read(again, { what: 'content', place: title, role: 'editor', after: undefined, limit: 100 })
  expect(result).toMatchObject({
    text: [
      {
        builds: [
          { order: 1, phase: 'entrance', startMs: 0 },
          { order: 2, phase: 'exit', startMs: 600 },
        ],
      },
    ],
  })
})
it('D11 F04 changes the builds of a deck again after PowerPoint has saved it with its own order of attributes [cap:SL-59]', () => {
  const { book, title } = built(),
    before = asFile(book.deck),
    turned = changedFile(before, (path, xml) =>
      path === book.deck.slides[2]?.path
        ? xml.replace(
            /<p:cTn ([^>]*?)(\/?)>/g,
            (_, inside: string, end: string) =>
              ['<p:cTn', ...(inside.match(/[^ ]+="[^"]*"/g) ?? []).reverse()].join(' ') + end + '>',
          )
        : xml,
    )
  expect(turned).not.toEqual(before)
  const back = new TryDeck(saveSnapshot(readDeck(turned).deck))
  back.does({ edit: 'setBuilds', slide: 'Slide 3', builds: [{ at: title, phase: 'exit', durationMs: 300 }] })
  expect(inside(inside(mainSequence(back))[0])).toHaveLength(1)
})
