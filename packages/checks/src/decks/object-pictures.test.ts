import { readFile } from 'node:fs/promises'
import { deckPages, openSnapshot, readDeck, snapshotFor, type DeckReader } from '@office/deck'
import { loadFonts, openAnyPicture, type Instruction, type PictureTools } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, TryDeck } from './try-deck.ts'

const fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url)))
const onlyMarks = (): never => {
  throw new Error('This picture holds no marks')
}
const tools: PictureTools<never> = {
  decoded: onlyMarks,
  fromPixels: onlyMarks,
  pixelsOf: onlyMarks,
  close: onlyMarks,
  words: (bytes, encoding) => new TextDecoder(encoding).decode(bytes),
}
const written = (rows: readonly Instruction[]): readonly string[] =>
  rows.flatMap((item) => (item.kind === 'glyphs' ? [item.text] : 'inside' in item ? written(item.inside) : []))
async function marksOn(deck: DeckReader, rows: readonly Instruction[]): Promise<readonly Instruction[]> {
  const marks: Instruction[] = []
  for (const row of rows) {
    if (row.kind === 'picture') {
      const part = deck.part(row.media),
        picture = part?.content.kind === 'bytes' ? await openAnyPicture(part.content.bytes, tools, fonts) : undefined
      if (picture === undefined) throw new Error('An embedded file has no picture that can be drawn')
      expect(picture.notes).toEqual([])
      marks.push(picture.placed(row.frame, row.crop))
    } else if ('inside' in row) marks.push({ ...row, inside: await marksOn(deck, row.inside) })
    else marks.push(row)
  }
  return marks
}
const frames = (file: TryDeck) => {
  const office = OfficePackage.open(asFile(file.deck)),
    xml = office.text(office.paths.find((p) => p.startsWith('ppt/slides/slide')) ?? '') ?? ''
  return Array.from(
    xml.matchAll(/<p:xfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/><\/p:xfrm>/g),
    (m) => m.slice(1).map((n) => Number(n) / 12_700),
  )
}
const embed = (upload: string, name?: string) => ({
  edit: 'setObject',
  at: 'Slide 1',
  upload,
  ...(name === undefined ? {} : { name }),
})
function blank() {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
it('D10 U01 steps each embedded file aside from the one that is already there and keeps it on the slide [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', () => {
  const file = blank(),
    { width, height } = file.deck.size
  file.does(embed('u_workbook'))
  file.does(embed('u_letter'), embed('u_show'))
  const [first, second, third] = frames(file)
  if (first === undefined) throw new Error('No embedded file has a frame')
  const [x = 0, y = 0, across = 0, down = 0] = first
  expect([x + across / 2, y + down / 2]).toEqual([width / 2, height / 2])
  expect(second).toEqual([x + 14, y + 14, across, down])
  expect(third).toEqual([x + 28, y + 28, across, down])
  for (let i = 0; i < 60; i++) file.does(embed('u_workbook'))
  const all = frames(file)
  expect(all).toHaveLength(63)
  expect(new Set(all.map(([left, top]) => `${String(left)} ${String(top)}`)).size).toBe(63)
  for (const [left = -1, top = -1, wide = 0, high = 0] of all) {
    expect(Math.min(left, top)).toBeGreaterThanOrEqual(0)
    expect(left + wide).toBeLessThanOrEqual(width)
    expect(top + high).toBeLessThanOrEqual(height)
  }
  const position = { x, y, width: across, height: down }
  file.does({ ...embed('u_workbook'), position })
  expect(frames(file).at(-1)).toEqual([x, y, across, down])
})
it('D10 U01 shows the name and the kind of an embedded file on its picture, shortens a long name and says nothing of its content [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', async () => {
  const long = 'Quarterly revenue forecast for every region 2027',
    file = blank()
  file.does(embed('u_workbook', 'Budget'), embed('u_letter', long), embed('u_show', 'Présentation d’Été'))
  const shown = async (deck: DeckReader) =>
    written(await marksOn(deck, deckPages(deck, fonts).page(0)?.instructions ?? [])).join('|')
  for (const deck of [file.deck, readDeck(asFile(file.deck)).deck, openSnapshot(snapshotFor(file.deck, 'viewer'))]) {
    const text = await shown(deck)
    for (const part of ['Budget', 'Excel', 'Quarterly rev', 'Word', 'Présentation d’Été', 'PowerPoint'])
      expect(text).toContain(part)
    expect(text).not.toContain(long)
    expect(text).toContain('…')
  }
  file.does({ edit: 'setObject', at: 'Slide 1/Budget', upload: 'u_letter' })
  expect(await shown(file.deck)).toContain('Budget')
  expect(await shown(file.deck)).not.toContain('Excel')
})
