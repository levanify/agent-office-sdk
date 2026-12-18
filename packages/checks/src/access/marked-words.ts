import type { Role } from '@office/core'

export interface Marked { readonly word: string; readonly least: Role }
const marked = (least: Role) => (where: string): Marked => ({ word: `qx${where}zv`, least })
const [all, commenters, editors] = [marked('viewer'), marked('commenter'), marked('editor')]
export const words = {
  workspace: all('workspace'), folder: all('folder'),
  bookTitle: all('booktitle'), cell: all('cell'), hiddenCell: all('hiddencell'), sheet: all('sheet'), hiddenSheet: all('hiddensheet'), tableName: all('tablename'), definedName: all('definedname'), chartTitle: all('charttitle'), chartName: all('chartname'), formulaText: all('formulatext'),
  deckTitle: all('decktitle'), slide: all('slide'), hiddenSlide: all('hiddenslide'), shapeName: all('shapename'), deckChart: all('deckchart'), seriesName: all('seriesname'), altText: all('alttext'),
  reportTitle: all('reporttitle'), paragraph: all('paragraph'), footnote: all('footnote'), header: all('header'), inserted: all('inserted'), caption: all('caption'),
  bookComment: commenters('bookcomment'), deckComment: commenters('deckcomment'), reportComment: commenters('reportcomment'),
  note: editors('cellnote'), speaker: editors('speaker'), hiddenText: editors('hiddentext'), deletedText: editors('deletedtext'), tracker: editors('tracker'),
  property: editors('property'), custom: editors('customproperty'), strangePart: editors('strangepart'), chartBook: editors('chartbook'), spareText: editors('sparetext'),
  past: editors('past'), history: editors('historysays'), draft: editors('draft'), approval: editors('approval'), upload: editors('upload'), sourceFile: all('sourcefile'),
} as const satisfies Readonly<Record<string, Marked>>
export const everyWord: readonly Marked[] = Object.values(words)
export const wordsIn = (text: string): readonly string[] => everyWord.filter((w) => text.toLowerCase().includes(w.word)).map((w) => w.word)
