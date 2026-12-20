import { ParagraphCache, type FontBook } from '@office/draw'
import {
  cameBack, changed, changeFor, common, copy, deck, differences, endings, fitsNoMore, guarded, leftAsItWas, links, linksShown, markOf, pages, placeOf, read, readOffice, searchEntries, seenSlide, shownAt, signedBy, snapshotFor, textFits, valueAt, writeOffice, withoutNumbers, type Deck, type DeckReader,
} from '@office/deck'
import { serve, type Served } from '../artifacts/open-file.ts'
import { citedFiles } from './cited-files.ts'

export const decks = (fonts: FontBook): Served => serve<DeckReader, Deck>({
  name: 'deck', core: deck, common, endings, readOffice, writeOffice: (file, ask) => writeOffice(file, { ...ask, copy: ask.copy === 'refresh' ? 'full' : ask.copy, fits: textFits(file, fonts) }), read, searchEntries, pages: (file, place, _title, slides) => pages(file, place, fonts, slides), seen: (file, place) => seenSlide(file, place, new ParagraphCache(fonts)),
  cameBack, placeOf, shownAt, valueAt, marks: (deck) => (place) => markOf(deck, place), links, linksShown, cites: citedFiles, withoutNumbers,
  changed: (file, recorded, asked) => ({ ...changed(file, recorded, asked), errors: fitsNoMore(file, recorded, fonts) }), differences, guarded, leftAsItWas, copy, snapshotFor, signedBy, changeFor,
})
