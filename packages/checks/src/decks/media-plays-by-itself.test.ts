import { read, readDeck, saveSnapshot, writeDeck, type DeckReader } from '@office/deck'
import { attribute, at, child, elementsOf, everyElement, OfficePackage, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, reopened, TryDeck } from './try-deck.ts'

const slide = 'Slide 1',
  title = slide + '/Title 1',
  voice = slide + '/Voice',
  film = slide + '/Clip',
  frame = { x: 135, y: 45, width: 480, height: 270 }
function withClips(): TryDeck {
  const book = new TryDeck()
  book.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'One' })
  book.does({ edit: 'setMedia', at: slide, upload: 'u_audio', name: 'Voice' })
  book.does({ edit: 'setMedia', at: slide, upload: 'u_video', poster: 'u_poster', name: 'Clip', position: frame })
  return book
}
function tagged(deck: DeckReader, name: string): readonly Element[] {
  const tree = deck.tree(deck.slides[0]?.path ?? '')
  return tree === undefined ? [] : [...everyElement(tree)].filter((one) => one.name === name)
}
function numberOf(deck: DeckReader, name: string): string | undefined {
  return attribute(
    tagged(deck, 'p:cNvPr').find((one) => attribute(one, 'name') === name),
    'id',
  )
}
const pars = (holder: Element | undefined): readonly Element[] => {
  const list = at(holder, 'p:cTn', 'p:childTnLst')
  return list === undefined ? [] : elementsOf(list).filter((one) => one.name === 'p:par')
}
const startOf = (par: Element | undefined) => attribute(at(par, 'p:cTn', 'p:stCondLst', 'p:cond'), 'delay')
function effects(deck: DeckReader) {
  const main = tagged(deck, 'p:seq').find((one) => attribute(child(one, 'p:cTn'), 'nodeType') === 'mainSeq')
  return pars(main)
    .flatMap(pars)
    .flatMap((start) =>
      pars(start).map((effect) => {
        const clock = child(effect, 'p:cTn'),
          command = at(clock, 'p:childTnLst', 'p:cmd')
        return {
          from: startOf(start),
          delay: startOf(effect),
          type: attribute(clock, 'nodeType'),
          preset: attribute(clock, 'presetClass'),
          command: attribute(command, 'cmd'),
          lasts: attribute(at(command, 'p:cBhvr', 'p:cTn'), 'dur'),
          shape: attribute(at(command, 'p:cBhvr', 'p:tgtEl', 'p:spTgt'), 'spid'),
        }
      }),
    )
}
function shown(deck: DeckReader, place: string): unknown {
  const answer = read(deck, { what: 'content', place, role: 'editor', after: undefined, limit: 100 })
  return 'text' in answer ? answer.text[0] : answer
}
const plays = { from: '0', delay: '0', preset: 'mediacall', command: 'playFrom(0.0)' }
const builds = [
  { at: title, phase: 'entrance', durationMs: 500 },
  { at: title, phase: 'emphasis', durationMs: 800, delayMs: 250 },
  { at: title, phase: 'exit', durationMs: 900, delayMs: 100 },
]

it('D11 F04 starts sound and video that play by themselves with an effect in the main sequence, where PowerPoint looks for it [cap:SL-42] [cap:SL-43]', () => {
  const book = withClips()
  book.does({ edit: 'setMedia', at: voice, playback: 'automatic', startMs: 200, endMs: 1600 })
  expect(effects(book.deck)).toEqual([
    { ...plays, type: 'afterEffect', lasts: '1400', shape: numberOf(book.deck, 'Voice') },
  ])
  book.does({ edit: 'setMedia', at: film, playback: 'automatic' })
  const again = reopened(book.deck)
  expect(effects(again)).toEqual([
    { ...plays, type: 'afterEffect', lasts: '1400', shape: numberOf(again, 'Voice') },
    { ...plays, type: 'withEffect', lasts: '2000', shape: numberOf(again, 'Clip') },
  ])
  const waits = [...tagged(again, 'p:audio'), ...tagged(again, 'p:video')].map((one) =>
    attribute(at(one, 'p:cMediaNode', 'p:cTn', 'p:stCondLst', 'p:cond'), 'delay'),
  )
  expect(waits).toEqual(['indefinite', 'indefinite'])
})
it('D11 F04 keeps a clip that starts on a click out of the main sequence, also after it played by itself [cap:SL-42] [cap:SL-43]', () => {
  const book = withClips(),
    before = asFile(book.deck)
  expect(effects(book.deck)).toEqual([])
  book.does({ edit: 'setMedia', at: film, playback: 'automatic' })
  expect(effects(book.deck)).toHaveLength(1)
  expect(shown(reopened(book.deck), voice)).toMatchObject({ media: { playback: 'click' } })
  book.does({ edit: 'setMedia', at: film, playback: 'click' })
  expect(asFile(book.deck)).toEqual(before)
})
it('D11 D06 plays sound beside builds without moving them, also after PowerPoint saved the deck with its own order of attributes [cap:SL-42] [cap:SL-59]', () => {
  const book = withClips()
  book.does({ edit: 'setBuilds', slide, builds })
  const alone = shown(book.deck, title)
  book.does({ edit: 'setMedia', at: voice, playback: 'automatic' })
  expect(effects(book.deck).map(({ from, delay, type, preset }) => [from, delay, type, preset])).toEqual([
    ['0', '0', 'afterEffect', 'mediacall'],
    ['0', '0', 'withEffect', 'entr'],
    ['0', '750', 'withEffect', 'emph'],
    ['0', '1650', 'withEffect', 'exit'],
  ])
  expect(shown(reopened(book.deck), title)).toEqual(alone)
  const turned = changedFile(asFile(book.deck), (path, xml) =>
    path === book.deck.slides[0]?.path
      ? xml.replace(
          /<p:cTn ([^>]*?)(\/?)>/g,
          (_, inside: string, end: string) =>
            ['<p:cTn', ...(inside.match(/[^ ]+="[^"]*"/g) ?? []).reverse()].join(' ') + end + '>',
        )
      : xml,
  )
  const back = new TryDeck(saveSnapshot(readDeck(turned).deck))
  back.does({ edit: 'setMedia', at: voice, startMs: 500 })
  expect(shown(back.deck, voice)).toMatchObject({ media: { playback: 'automatic', startMs: 500 } })
  expect(shown(back.deck, title)).toEqual(alone)
  expect(effects(back.deck)[0]).toMatchObject({ command: 'playFrom(0.0)', lasts: '1500' })
  back.does({ edit: 'deleteShapes', shapes: [voice] })
  expect(effects(back.deck).map(({ from, type }) => [from, type])).toEqual([
    ['0', 'afterEffect'],
    ['500', 'afterEffect'],
    ['1550', 'afterEffect'],
  ])
  expect(shown(back.deck, title)).toEqual(alone)
})
it('D11 P08 leaves no start of a sound or video in a clean copy, which has no clips [cap:SL-42] [cap:SL-43]', () => {
  const book = withClips()
  book.does({ edit: 'setMedia', at: voice, playback: 'automatic' })
  book.does({ edit: 'setMedia', at: film, playback: 'automatic' })
  const path = book.deck.slides[0]?.path ?? '',
    full = OfficePackage.open(asFile(book.deck)).text(path),
    clean = OfficePackage.open(writeDeck(book.deck, { copy: 'clean' }).bytes).text(path)
  expect(full).toContain('playFrom(0.0)')
  expect(clean).toContain('Voice')
  expect(clean).not.toContain('p:cmd')
})
