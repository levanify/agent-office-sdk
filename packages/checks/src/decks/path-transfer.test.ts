import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot } from '@office/deck'
import { at } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { asFile, changedFile, TryDeck } from './try-deck.ts'

const path = 'Slide 1/Path'
const plain = {
  edit: 'addShape',
  slide: 'Slide 1',
  name: 'Path',
  kind: 'text',
  text: 'The outlook',
  position: { x: 60, y: 70, width: 300, height: 90 },
}
const first = () => {
  const file = new TryDeck()
  file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  return file
}
const style = (warp: unknown) => ({ edit: 'setShapeStyle', shapes: [path], look: { textBox: { warp } } })
function inspect(file: TryDeck) {
  const result = read(file.deck, {
    role: 'viewer',
    what: 'object',
    place: 'Text format of ' + path,
    after: undefined,
    limit: 1,
  })
  if (isRefusal(result)) throw Error(result.message)
  return Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
    JSON.parse(result.objects?.[0]?.text ?? 'null'),
  )
}
it('D08 keeps a wave and its amplitude when duplicating an editable slide text box [cap:SL-18] [cap:CMD-DECK-ADD-SHAPE]', () => {
  const file = first()
  const warp = { preset: 'wave', bend: 9 }
  expect(file.tries({ ...plain, look: { textBox: { warp } } })).not.toHaveProperty('refused')
  file.does({ edit: 'duplicateSlide', slide: 'Slide 1' })
  for (const index of [1, 2]) {
    const native = at(file.shapes(index)[0]?.element, 'p:txBody', 'a:bodyPr', 'a:prstTxWarp')
    expect(native?.attributes['prst']).toBe('textWave1')
    expect(at(native, 'a:avLst', 'a:gd')?.attributes).toMatchObject({ name: 'adj1', fmla: 'val 9000' })
  }
})
it('D08 changes the curve independently of words and replays both after undo [cap:SL-18] [cap:CMD-DECK-SET-SHAPE-STYLE] [cap:CMD-DECK-SET-TEXT]', () => {
  const file = first()
  file.does(plain)
  const before = file.save()
  const warp = { preset: 'down', bend: 6 }
  const changed = file.tries(style(warp), { edit: 'setText', at: path, text: 'Revised' })
  expect(changed).not.toHaveProperty('refused')
  if (isRefusal(changed)) throw Error(changed.message)
  expect(inspect(file)).toMatchObject({ text: 'Revised', display: { warp } })
  file.shared.takeBack(changed)
  expect(file.save()).toEqual(before)
  file.shared.replay(changed)
  expect(inspect(file)).toMatchObject({ text: 'Revised', display: { warp } })
})
it('D07 reads an imported downward slant with a native guide before changing the wrap setting [cap:SL-18] [cap:CMD-DECK-SET-SHAPE-STYLE]', () => {
  const base = first()
  base.does(plain)
  const bytes = changedFile(asFile(base.deck), (path, xml) =>
    path === base.deck.slides[0]?.path
      ? xml.replace(
          '<a:spAutoFit',
          '<a:prstTxWarp prst="textSlantDown"><a:avLst><a:gd name="adj" fmla="val 7500"/></a:avLst></a:prstTxWarp><a:spAutoFit',
        )
      : xml,
  )
  const file = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  expect(at(file.shapes(1)[0]?.element, 'p:txBody', 'a:bodyPr', 'a:prstTxWarp')?.attributes['prst']).toBe(
    'textSlantDown',
  )
  expect(inspect(file)).toMatchObject({ display: { warp: { preset: 'slantDown', bend: 7.5 } } })
  file.does({ edit: 'setShapeStyle', shapes: [path], look: { textBox: { wrap: false } } })
  expect(inspect(file)).toMatchObject({ display: { warp: { preset: 'slantDown', bend: 7.5 } } })
})
