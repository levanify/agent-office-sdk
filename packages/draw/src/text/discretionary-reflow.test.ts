import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { loadFonts } from '../fonts/font-book.ts'
import { drawLine } from './draw-line.ts'
import { layParagraph } from './lay-paragraph.ts'
import { plainParagraph } from './paragraph.ts'
it('D01 retries discretionary breaks after a preceding word or a selected hyphen [cap:DO-26]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL('../../fonts/' + file, import.meta.url)))
  const layout = (text: string, width: number) =>
    layParagraph(
      plainParagraph([{ text, font: { family: 'Arial', bold: false, italic: false }, size: 12, colour: '#000000' }]),
      width,
      fonts,
    )
  const room = layout('alpha-', 200).lines[0]?.width
  if (room === undefined || room <= 0) throw Error('No reference width')
  const laid = layout('left alpha\u00adalpha\u00adbeta', room)
  const drawn = laid.lines.map((line) =>
    drawLine(laid, line, 0, 0)
      .flatMap((i) => (i.kind === 'glyphs' ? [i.text] : []))
      .join('')
      .trimEnd(),
  )
  expect(drawn).toEqual(['left', 'alpha-', 'alpha-', 'beta'])
})
