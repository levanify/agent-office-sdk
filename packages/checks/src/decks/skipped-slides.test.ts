import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { pages, read, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { loadFonts } from '@office/draw'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

function hidden(deck: DeckReader) {
  const result = read(deck, { what: 'outline', place: undefined, limit: 10, after: undefined, role: 'viewer' })
  if (isRefusal(result)) throw Error(result.message)
  return result.outline?.filter((item) => item.place !== 'Deck').map((item) => item.title.includes('hidden'))
}
it('D06 D12 matches the slide-only outline to default printing without hiding direct navigation [cap:SL-07] [cap:CMD-DECK-SET-SLIDE]', async () => {
  const folder = new URL('../../../draw/fonts/', import.meta.url)
  const fonts = await loadFonts((file) => readFile(new URL(file, folder)))
  const source = new TryDeck()
  source.does(
    ...['Intro', 'Interlude', 'Summary'].map((title) => ({
      edit: 'addSlide',
      layout: 'Title Only',
      where: 'end',
      title,
    })),
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
  )
  const initial = asFile(source.deck)
  for (const flag of ['false', 'off', '0', 'true', 'on', '1', undefined]) {
    const imported = readDeck(
      changedFile(initial, (path, text) =>
        path.startsWith('ppt/slides/')
          ? text.replace(' show="0"', flag === undefined ? '' : ' show="' + flag + '"')
          : text,
      ),
    ).deck
    const file = new TryDeck(saveSnapshot(imported))
    const second = file.deck.slides[1]
    if (!second) throw Error('Missing second slide')
    const skip = flag === 'false' || flag === 'off' || flag === '0'
    expect(file.deck.tree(second.path)?.attributes['show']).toBe(flag)
    const print = pages(file.deck, undefined, fonts, { layout: 'slides' })
    if (isRefusal(print)) throw Error(print.message)
    expect(Array.from({ length: print.count }, (_, i) => print.page(i)?.sourceNumber)).toEqual(
      skip ? [1, 3] : [1, 2, 3],
    )
    expect(hidden(file.deck)).toEqual([false, skip, false])
    const direct = pages(file.deck, second.id, fonts)
    if (isRefusal(direct)) throw Error(direct.message)
    expect(direct.page(0)?.title).toBe('Interlude')
    expect(pages(file.deck, undefined, fonts, { layout: 'slides', includeHidden: true })).toHaveProperty('count', 3)
    const changed = file.does({ edit: 'setSlide', slide: second.id, hidden: !skip })
    const saved = asFile(file.deck)
    expect(checkPackage(OfficePackage.open(saved))).toEqual([])
    expect(hidden(readDeck(saved).deck)).toEqual([false, !skip, false])
    file.shared.takeBack(changed)
    expect(file.deck.tree(second.path)?.attributes['show']).toBe(flag)
    expect(hidden(readDeck(asFile(file.deck)).deck)).toEqual([false, skip, false])
  }
})
