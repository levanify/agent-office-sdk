import { Schema } from 'effect'
import { isRefusal } from '@office/core'
import { read, readDeck, saveSnapshot } from '@office/deck'
import { at, child, checkPackage, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, filled, TryDeck } from './try-deck.ts'

const source = 'Slide 3/Oval 2',
  target = 'Slide 3/Rectangle 3'
const copy = { edit: 'copyFormat', source, targets: [target], attributes: ['fill'] }
const first = 'Slide 2/Table 2/A2',
  second = 'Slide 2/Table 2/B2',
  last = 'Slide 2/Table 2/C2'
it('D08 refuses repeated aliases, malformed requests and a failed last target without committing other changes [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = filled()
  const before = file.save()
  const alias = file.shapes(3).find((shape) => shape.name === 'Rectangle 3')?.id
  const sample = file.shapes(3).find((shape) => shape.name === 'Oval 2')?.id
  expect(alias).toBeDefined()
  expect(sample).toBeDefined()
  for (const invalid of [
    { targets: [target, alias] },
    { targets: [sample] },
    { targets: [target, last] },
    { targets: [target, 'Slide 3/absent'] },
    { source: first },
    { attributes: ['geometry'] },
    { attributes: [] },
    { attributes: ['line', 'line'] },
    { targets: [] },
  ]) {
    expect(
      file.tries({ edit: 'setShapeStyle', shapes: [source], look: { fill: '#123456' } }, { ...copy, ...invalid }),
    ).toMatchObject({ refused: 'invalid' })
    expect(file.save()).toEqual(before)
  }
  expect(
    file.tries(copy, { edit: 'copyFormat', source, targets: ['Slide 2/Table 2'], attributes: ['text'] }),
  ).toMatchObject({ refused: 'unsupported' })
  expect(file.save()).toEqual(before)
})
it('D08 applies one cell’s typography to two other cells without moving data or changing the sampled cell [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = filled()
  file.does(
    { edit: 'setTextStyle', at: first, style: { size: 24, bold: true } },
    { edit: 'setParagraphStyle', at: first, style: { align: 'centre' } },
  )
  const before = file.save()
  const result = file.does({
    edit: 'copyFormat',
    source: first,
    targets: [second, last],
    attributes: ['text', 'paragraph'],
  })
  const sourceChange = file.does({ edit: 'setTextStyle', at: first, style: { size: 18 } })
  expect(file.shared.clashes(result.touched, sourceChange.touched)).toBe(true)
  file.shared.takeBack(sourceChange)
  const bytes = asFile(file.deck)
  expect(checkPackage(OfficePackage.open(bytes))).toEqual([])
  const table = readDeck(bytes).deck
  for (const [place, text] of [
    [first, '2026'],
    [second, '120'],
    [last, '80'],
  ] as const) {
    const answer = read(table, {
      what: 'object',
      place: 'Text format of ' + place,
      limit: 5,
      after: undefined,
      role: 'viewer',
    })
    if (isRefusal(answer)) throw Error(answer.message)
    expect(
      Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.Unknown))(
        JSON.parse(answer.objects?.[0]?.text ?? 'null'),
      ),
    ).toMatchObject({
      text,
      style: { size: 24, bold: true },
      paragraphStyle: { align: 'centre' },
    })
  }
  file.shared.takeBack(result)
  expect(file.save()).toEqual(before)
})
it('D08 retains theme inheritance and native overrides of a copied line between two members of a group [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = filled()
  file.does({
    edit: 'setShapeStyle',
    shapes: [source],
    look: { line: { width: 4, colour: { theme: 'accent3' } }, fill: '#BBCCDD' },
  })
  const shape = (deck: TryDeck, name: string) => deck.shapes(3).find((s) => s.name === name)?.element
  const before = shape(file, 'Oval 2')
  const line = at(before, 'p:spPr', 'a:ln')
  expect(at(line, 'a:solidFill', 'a:schemeClr')?.attributes['val']).toBe('accent3')
  file.does({ ...copy, attributes: ['line'] })
  expect(shape(file, 'Oval 2')).toEqual(before)
  expect(at(shape(file, 'Rectangle 3'), 'p:spPr', 'a:ln')).toEqual(line)
})
it('D08 refuses a related picture in a shape fill without changing a group member [cap:SL-13] [cap:CMD-DECK-COPY-FORMAT]', () => {
  const file = filled()
  file.does({ edit: 'setShapeStyle', shapes: [source], look: { fill: '#BBCCDD' } })
  const bytes = changedFile(asFile(file.deck), (path, xml) =>
    path === file.deck.slides[2]?.path
      ? xml.replace(
          /<a:solidFill><a:srgbClr val="BBCCDD"\s*\/><\/a:solidFill>/,
          '<a:blipFill><a:blip r:embed="rId17"/></a:blipFill>',
        )
      : xml,
  )
  const imported = new TryDeck(saveSnapshot(readDeck(bytes).deck))
  const item = imported.shapes(3).find((shape) => shape.name === 'Oval 2')?.element
  if (!item) throw Error('Missing oval')
  expect([...everyElement(item)].some((e) => e.name === 'a:blip')).toBe(true)
  expect(textOf(child(item, 'p:txBody'))).toBe('Round')
  const before = imported.save()
  expect(imported.tries(copy)).toMatchObject({ refused: 'unsupported' })
  expect(imported.save()).toEqual(before)
})
