import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { deckPages, read, readDeck, saveSnapshot, writeDeck } from '@office/deck'
import { loadFonts, type FontBook, type Instruction } from '@office/draw'
import { at, checkPackage, child, OfficePackage, textOf } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

let fonts: FontBook
beforeAll(async () => {
  fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
})
const address = 'Slide 1/Market'
const text = 'MMMMMMMMMMM'
const plain = {
  edit: 'addShape',
  kind: 'rect',
  name: 'Market',
  slide: 'Slide 1',
  position: { x: 80, y: 90, width: 290, height: 115 },
  text,
  textStyle: { bold: true, size: 24 },
  paragraphStyle: { align: 'centre' },
}
const style = (warp: unknown) => ({ edit: 'setShapeStyle', shapes: [address], look: { textBox: { warp } } })
const slide = () => {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
const shape = (file: TryDeck) => file.shapes(1)[0]?.element
const warp = (file: TryDeck) => at(shape(file), 'p:txBody', 'a:bodyPr', 'a:prstTxWarp')
const flat = (items: readonly Instruction[]): readonly Instruction[] =>
  items.flatMap((i) => ('inside' in i ? flat(i.inside) : [i]))
function positions(file: TryDeck) {
  const page = deckPages(file.deck, fonts).page(0)
  return flat(page?.instructions ?? []).flatMap((i) => (i.kind === 'glyphs' ? i.glyphs.map((g) => g.y) : []))
}
function inspect(file: TryDeck) {
  const data = read(file.deck, {
    role: 'viewer',
    what: 'object',
    place: 'Text format of ' + address,
    after: undefined,
    limit: 1,
  })
  if (isRefusal(data)) throw Error(data.message)
  return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
    JSON.parse(data.objects?.[0]?.text ?? 'null'),
  )
}
it('D08 inserts upward curved writing and restores flat glyph baselines after an explicit reset [cap:SL-18] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const file = slide()
  const preset = 'up',
    bend = 10
  expect(file.tries({ ...plain, look: { textBox: { warp: { preset, bend } } } })).not.toHaveProperty('refused')
  expect(warp(file)?.attributes['prst']).toBe('textCurveUp')
  expect(at(warp(file), 'a:avLst', 'a:gd')?.attributes['fmla']).toBe('val 10000')
  expect(inspect(file)).toMatchObject({ display: { warp: { preset, bend } }, text })
  const first = positions(file)
  expect(first).toHaveLength(text.length)
  expect(first[5]).toBeLessThan((first[0] ?? 0) - 4)
  const reset = file.does(style('none'))
  expect(new Set(positions(file)).size).toBe(1)
  expect(inspect(file)).toMatchObject({ display: { warp: 'none' } })
  file.shared.takeBack(reset)
  expect(positions(file)).toEqual(first)
})
it('D08 keeps all six paths editable with native adjustments and unchanged rotation and bounds [cap:SL-18] [cap:CMD-DECK-SET-SHAPE-STYLE] [cap:CMD-DECK-SET-TEXT]', () => {
  const file = slide()
  file.does({ ...plain, position: { ...plain.position, rotation: 27 } })
  const bounds = at(shape(file), 'p:spPr', 'a:xfrm')
  for (const [preset, native] of Object.entries({
    up: 'textCurveUp',
    down: 'textCurveDown',
    wave: 'textWave1',
    doubleWave: 'textDoubleWave1',
    slantUp: 'textSlantUp',
    slantDown: 'textSlantDown',
  })) {
    const before = file.save()
    const change = file.tries(style({ preset, bend: 8 }), { edit: 'setText', at: address, text: 'Updated forecast' })
    expect(change).not.toHaveProperty('refused')
    if (isRefusal(change)) throw Error(change.message)
    for (const copy of ['full', 'clean'] as const) {
      const bytes = writeDeck(file.deck, { copy }).bytes
      expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
      const opened = new TryDeck(saveSnapshot(readDeck(bytes).deck))
      expect(at(shape(opened), 'p:spPr', 'a:xfrm')).toEqual(bounds)
      expect(textOf(child(shape(opened), 'p:txBody'))).toBe('Updated forecast')
      expect(warp(opened)?.attributes['prst']).toBe(native)
      expect(inspect(opened)).toMatchObject({ display: { warp: { preset, bend: 8 } }, text: 'Updated forecast' })
      expect(new Set(positions(opened)).size).toBeGreaterThan(3)
    }
    file.shared.takeBack(change)
    expect(file.save()).toEqual(before)
  }
})
it('D07 distinguishes an unsupported imported path and preserves every adjustment across unrelated changes [cap:SL-18] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const base = slide()
  base.does(plain)
  const bytes = changedFile(asFile(base.deck), (path, xml) =>
    path === base.deck.slides[0]?.path
      ? xml.replace(
          /<a:bodyPr([^>]*?)\s*\/>/,
          '<a:bodyPr$1><a:prstTxWarp prst="textRingInside"><a:avLst><a:gd name="adj" fmla="val 7250"/></a:avLst></a:prstTxWarp></a:bodyPr>',
        )
      : xml,
  )
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const original = warp(file)
  expect(original?.attributes['prst']).toBe('textRingInside')
  expect(inspect(file)).toMatchObject({ display: { warp: { imported: 'textRingInside' } } })
  file.does({ edit: 'setShapeStyle', shapes: [address], look: { textBox: { wrap: false } } })
  expect(warp(file)).toEqual(original)
  const before = file.save()
  for (const invalid of [
    { preset: 'unsupported' },
    { preset: 'wave', bend: -1 },
    { preset: 'up', bend: 120 },
    'ignore',
  ])
    expect(file.tries(style(invalid))).toMatchObject({ refused: 'invalid' })
  expect(file.tries(style({ preset: 'wave' }), { ...style('none'), shapes: ['Slide 1/Missing'] })).toMatchObject({
    refused: 'invalid',
  })
  expect(file.save()).toEqual(before)
})
