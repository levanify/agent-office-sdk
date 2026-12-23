import { attribute, child, type Element } from '@office/ooxml'
import { lengthOf, switchOf, twips, valueOf, wholeOf } from '../../model/tree.ts'
import { numberFormats } from '../codes.data.ts'
import { Bytes } from './bytes.ts'

const size = 594,
  symbols: ReadonlySet<string> = new Set(['Symbol', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings'])
export function settingsTable(settings: Element | undefined): Uint8Array {
  const on = (name: string): boolean => switchOf(settings, name) === true,
    footnotes = child(settings, 'w:footnotePr'),
    endnotes = child(settings, 'w:endnotePr'),
    format = (holder: Element | undefined, usual: string): number => {
      const name = valueOf(holder, 'w:numFmt') ?? usual
      return numberFormats.find(([, one]) => one === name)?.[0] ?? 0
    },
    start = (holder: Element | undefined): number => Math.max(1, wholeOf(valueOf(holder, 'w:numStart')) ?? 1),
    tab = lengthOf(attribute(child(settings, 'w:defaultTabStop'), 'w:val')),
    foot = format(footnotes, 'decimal'),
    end = format(endnotes, 'lowerRoman')
  const out = new Bytes().fillTo(size)
  out.setWord(0, 0x22 | (on('w:evenAndOddHeaders') ? 1 : 0))
  out.setWord(2, start(footnotes) << 2)
  out.setWord(4, (on('w:trackRevisions') ? 0x8000 : 0) | (on('w:autoHyphenation') ? 0x1000 : 0))
  out.setWord(6, on('w:mirrorMargins') ? 0x20 : 0)
  out.setWord(10, tab === undefined ? 720 : twips(tab))
  out.setWord(14, 360)
  out.setWord(52, start(endnotes) << 2)
  out.setWord(54, 3 | ((foot & 15) << 2) | ((end & 15) << 6))
  out.setWord(492, foot)
  out.setWord(494, end)
  return out.done()
}
export function fontTable(names: readonly string[]): Uint8Array {
  const out = new Bytes().word(names.length).word(0)
  for (const full of names) {
    const name = full.slice(0, 64)
    out
      .byte(39 + 2 * (name.length + 1))
      .byte(4)
      .word(400)
      .byte(symbols.has(name) ? 2 : 0)
      .byte(0)
      .fillTo(out.length + 34)
      .text(name)
      .word(0)
  }
  return out.done()
}
