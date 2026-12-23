import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { openSnapshot, readOffice, writeOffice } from '@office/deck'
import { bytesOfText, OfficePackage, packFiles, textOfBytes } from '@office/ooxml'
import { asFile, TryDeck } from './try-deck.ts'

const math = 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  formula = `<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="${math}"><m:r><m:t>x+1</m:t></m:r></m:oMath></a14:m>`
const isSlide = (path: string): boolean => /^ppt\/slides\/[^/]+\.xml$/.test(path)
function deckWithFormula() {
  const deck = new TryDeck()
  deck.does({ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Growth' })
  const files = [...OfficePackage.entries(asFile(deck.deck))].map(([path, bytes]) => ({
    path,
    squeeze: true,
    bytes:
      !isSlide(path) || !textOfBytes(bytes).includes('Growth')
        ? bytes
        : bytesOfText(
            textOfBytes(bytes).replace(
              /<p:sp>[\s\S]*?<\/p:sp>/,
              (shape) =>
                `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${shape.replace('</a:p>', `${formula}</a:p>`)}</mc:Choice><mc:Fallback>${shape}</mc:Fallback></mc:AlternateContent>`,
            ),
          ),
  }))
  const read = readOffice(packFiles(files), 'Growth.pptx')
  if (isRefusal(read)) throw new Error(read.message)
  return openSnapshot(read.snapshot)
}
function slideIn(copy: 'clean' | 'full'): string {
  const left = writeOffice(deckWithFormula(), { copy, format: 'office', place: undefined })
  if (isRefusal(left)) throw new Error(left.message)
  return [...OfficePackage.entries(left.bytes)]
    .filter(([path]) => isSlide(path))
    .map(([, bytes]) => textOfBytes(bytes))
    .join('')
}

const formulaIn = (xml: string) => ({
  words: xml.includes('Growth'),
  formulas: [...xml.matchAll(/<m:t>([^<]*)<\/m:t>/g)].map(([, words]) => words),
  isEmpty: /<a14:m\/>/.test(xml),
})
const kept = { words: true, formulas: ['x+1'], isEmpty: false }
it('F01 keeps a formula in the text of a slide in the full copy [cap:SL-56]', () => {
  expect(formulaIn(slideIn('full'))).toEqual(kept)
})
it('F01 keeps a formula in the text of a slide in the clean copy [cap:SL-56]', () => {
  expect(formulaIn(slideIn('clean'))).toEqual(kept)
})
