import type { DeckReader } from '@office/deck'
import type { DocReader } from '@office/doc'
import type { TextToShow } from '@office/draw'
import type { WorkbookReader } from '@office/sheet'

type Part = NonNullable<ReturnType<DeckReader['tree']>>
const plain = '0 '
const unusual = (text: string): string => (text.match(/[\u0300-\u{10ffff}]/gu) ?? []).join('')

class Faces {
  readonly #found = new Map<string, TextToShow>()
  add(family: string, bold: boolean, italic: boolean, text: string): void {
    const name = `${family} ${bold} ${italic}`, known = this.#found.get(name), more = unusual(text)
    if (known === undefined || more !== '') this.#found.set(name, { key: { family, bold, italic }, letters: (known?.letters ?? plain) + more })
  }
  get texts(): readonly TextToShow[] { return [...this.#found.values()].map(({ key, letters }) => ({ key, letters: [...new Set(letters)].join('') })) }
}

export function sheetFaces(book: WorkbookReader): readonly TextToShow[] {
  const faces = new Faces(), usual = book.style(0).font
  faces.add(usual.name, false, false, '')
  for (const sheet of book.sheets) {
    if (sheet.parts.drawings.length > 0) for (const bold of [false, true]) faces.add(book.theme.minor, bold, false, '')
    for (const row of sheet.filledRows.values()) for (const cell of row.values()) {
      const { name, bold, italic } = book.style(cell.style).font
      faces.add(name, bold, italic, typeof cell.typed === 'string' ? cell.typed : '')
      for (const { text, font } of cell.rich ?? []) faces.add(font?.name ?? name, font?.bold ?? bold, font?.italic ?? italic, text)
    }
  }
  return faces.texts
}

function* partsOf(tree: Part | undefined): Generator<Part> {
  if (tree === undefined) return
  yield tree
  for (const child of tree.children) if (typeof child !== 'string') yield* partsOf(child)
}
const wordsIn = (tree: Part): string => tree.children.map((child) => (typeof child === 'string' ? child : '')).join('')

export function documentFaces(doc: DocReader): readonly TextToShow[] {
  const faces = new Faces()
  for (const paragraph of doc.paragraphs) {
    const mark = doc.formatting.mark(paragraph)
    faces.add(mark.font, mark.bold, mark.italic, '')
    for (const run of partsOf(paragraph)) if (run.name === 'w:r') {
      const look = doc.formatting.run(run, paragraph)
      faces.add(look.font, look.bold, look.italic, [...partsOf(run)].filter((part) => part.name === 'w:t').map(wordsIn).join(''))
    }
  }
  return faces.texts
}

const isOn = (value: string | undefined): boolean => value === '1' || value === 'true'
export function deckFaces(deck: DeckReader): readonly TextToShow[] {
  const faces = new Faces(), families = new Set<string>(), looks = new Map([['', { bold: false, italic: false }]])
  let letters = ''
  for (const path of deck.paths) {
    const isTheme = /theme\/theme\d+\.xml$/.test(path)
    if (!isTheme && !/(?:slides|slideMasters)\/[^/]+\.xml$/.test(path)) continue
    for (const part of partsOf(deck.tree(path))) {
      const { typeface = '', b, i } = part.attributes
      if (part.name === 'a:latin' && typeface !== '' && !typeface.startsWith('+')) families.add(typeface)
      if (isTheme) continue
      if (isOn(b) || isOn(i)) looks.set(`${isOn(b)} ${isOn(i)}`, { bold: isOn(b), italic: isOn(i) })
      if (part.name === 'a:t') letters += unusual(wordsIn(part))
    }
  }
  for (const family of families) for (const { bold, italic } of looks.values()) faces.add(family, bold, italic, letters)
  return faces.texts
}
