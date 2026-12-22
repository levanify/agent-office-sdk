import { isRefusal, type Refusal } from '@office/core'
import { decks, readDeck, shapesOn } from '@office/deck'
import { shelfContext } from '@office/draw'
import { at, faultsOfFile } from '@office/ooxml'
import { boardFrames, registryOf, Workbench } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
function sample() {
  const top = {
    id: 'b_top',
    label: 'Root',
    x: 1e12,
    y: -2e12,
    width: 360,
    height: 240,
    parent: null,
    locked: false,
    clip: true,
  }
  const shape = {
    ...top,
    id: 'b_diamond',
    label: 'Approval',
    parent: top.id,
    x: 80,
    y: 40,
    width: 100,
    height: 60,
    style: { preset: 'diamond', fill: '#ffddee', colour: '#102030', bold: true, italic: true, size: 12, degrees: 15 },
  }
  const next = { ...top, id: 'b_next', label: 'Later' }
  const hidden = { ...top, id: 'b_private', label: 'Private', hidden: true, parent: top.id, x: 0, y: 0 }
  const frames = [
    top,
    shape,
    next,
    hidden,
    { ...hidden, hidden: undefined, id: 'b_child', parent: hidden.id },
    { ...next, id: 'b_sibling', label: 'Unselected' },
  ]
  return frames
}
function source(frames: readonly unknown[], layout = true) {
  const title = 'Review',
    snapshot = new TextEncoder().encode(JSON.stringify({ version: 1, title, frames }))
  const of = { name: 'board', title, type: 'board', from: 1, revision: 1, snapshot, changes: [] }
  const type = boardFrames({ layout })
  const work = new Workbench(registryOf([type]), undefined, (error) => {
    throw error
  })
  const send = (place: string | undefined, format: 'office' | 'csv' = 'office') =>
    work.carryOut({ name: 'write', takes: { of, how: { copy: 'clean', format, place } } })
  return { type, send, of, work }
}

it('A02 converts selected Board roots to native editable PowerPoint groups with their styles and local positions [cap:BO-49]', async () => {
  const { send, of, work } = source(sample())
  const before = value(await work.carryOut({ name: 'save', takes: { of } }))
  const written = await send('board.pptx:2:b_next,b_top')
  expect(written).toMatchObject({
    ending: 'pptx',
    faults: [],
    notCurrent: [],
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  })
  const { bytes } = value(written)
  expect(faultsOfFile(bytes)).toEqual([])
  const { deck } = readDeck(bytes, 'Review')
  const slides = deck.slides.map((s) => shapesOn(deck.tree(s.path)))
  expect(slides.map((items) => items.map((item) => item.kind))).toEqual([['shape'], ['group', 'shape', 'shape']])
  expect(slides.flatMap((items) => items.filter((item) => item.kind === 'shape').map((item) => item.name))).toEqual([
    'b_next',
    'b_top',
    'b_diamond',
  ])
  const diamond = slides[1]?.[2]?.element
  expect(at(diamond, 'p:spPr', 'a:prstGeom')?.attributes['prst']).toBe('diamond')
  expect(at(diamond, 'p:spPr', 'a:xfrm')?.attributes['rot']).toBe('900000')
  expect(at(diamond, 'p:spPr', 'a:xfrm', 'a:ext')?.attributes).toMatchObject({ cx: '2540000', cy: '1524000' })
  expect(at(diamond, 'p:spPr', 'a:xfrm', 'a:off')?.attributes).toMatchObject({ x: '3556000', y: '1397000' })
  expect(at(diamond, 'p:spPr', 'a:solidFill', 'a:srgbClr')?.attributes['val']?.toLowerCase()).toBe('ffddee')
  expect(at(diamond, 'p:txBody', 'a:p', 'a:r', 'a:rPr')?.attributes).toMatchObject({ b: '1', i: '1', sz: '2400' })
  const copy = value(decks.importOffice(bytes, 'Review.pptx', { context: shelfContext }))
  value(copy.edit([{ edit: 'setText', at: 'Slide 2/b_diamond', text: 'Accepted' }]))
  const next = value(decks.importOffice(value(copy.exportOffice()).bytes, 'Again.pptx', { context: shelfContext }))
  expect(JSON.stringify(value(next.read({ what: 'object', place: 'Slide 2' })))).toContain('Accepted')
  expect(await work.carryOut({ name: 'save', takes: { of } })).toEqual(before)
  next.dispose()
  copy.dispose()
})

it('A02 refuses missing, duplicate, hidden, invalid or oversized Board slide selections without changing Office import [cap:BO-49]', async () => {
  const { send, type } = source(sample())
  expect(type.capabilities.office).toBe(false)
  expect(type.readOffice(new Uint8Array(), 'Board.pptx')).toHaveProperty('refused', 'unsupported')
  expect(await send(undefined)).toHaveProperty('refused', 'unsupported')
  expect(await send('board.pptx:1:b_top', 'csv')).toHaveProperty('refused', 'unsupported')
  expect(await source([sample()[0]], false).send('board.pptx:1:b_top')).toHaveProperty('refused', 'unsupported')
  for (const address of [
    '1:b_missing',
    '1:b_top,b_top',
    '1:b_diamond',
    '1:b_private',
    '0:b_top',
    '1e500:b_top',
    '1e-300:b_top',
    '4:b_top',
    '1:',
    '1:b_next:other',
    '1:b_' + 'a'.repeat(2000),
  ]) {
    expect(await send('board.pptx:' + address)).toHaveProperty('refused', 'invalid')
  }
})
