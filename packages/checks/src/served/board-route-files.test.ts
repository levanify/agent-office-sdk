import { readFile } from 'node:fs/promises'
import { boards, copyBoard, vector } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext } from '@office/draw'
import { bytesOfText, everyElement, readXml, textOfBytes } from '@office/ooxml'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const first = { id: 'b_a', parent: null, x: 0, y: 0, width: 80, height: 50, locked: false, clip: true, label: 'From' }
const last = { ...first, id: 'b_b', x: 220, label: 'To' }
const edge = { id: 'e_ab', label: 'A & B', from: { id: first.id, side: 'right' }, to: { id: last.id, side: 'left' } }
const ask = { what: 'object', place: edge.id, after: undefined, limit: 4, role: 'viewer' } as const
function open(blocked: boolean) {
  const frames = blocked ? [first, last, { ...first, id: 'b_c', x: 70 }] : [first, last]
  const data = { version: 1, title: 'Diagram', frames, edges: [edge] }
  return boardFrames({ layout: true, allow: (name) => name === 'connectFrames' || name === 'reconnectFrames' }).open(
    bytesOfText(JSON.stringify(data)),
  )
}

it('F09 renders a reopened connector as an SVG arrow and remaps both endpoints on a detached Board copy [cap:BO-12]', async () => {
  const file = open(false),
    bytes = file.snapshotFor('viewer')
  const host = { context: shelfContext }
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const xml = (data: Uint8Array) => {
    const board = value(boards.open(data, host))
    return textOfBytes(value(vector(board.reader, { x: -10, y: -10, width: 320, height: 90 }, fonts)).bytes)
  }
  const output = xml(bytes),
    parts = [...everyElement(readXml(output))]
  expect(parts.filter((p) => p.name === 'path' && p.attributes['stroke'] === '#192738')).toHaveLength(1)
  expect(parts.filter((p) => p.name === 'path' && p.attributes['fill'] === '#192738')).toHaveLength(1)
  expect(output).toContain('A &amp; B')
  let next = 0
  const copy = value(copyBoard(bytes, 'New', () => String(++next)))
  const second = boardFrames({ layout: true, allow: (name) => name === 'connectFrames' }).open(copy)
  expect(second.read({ ...ask, place: 'e_3' })).toMatchObject({
    objects: [{ id: 'e_3', text: 'A & B', edge: { from: { id: 'b_1' }, to: { id: 'b_2' } } }],
  })
  expect(second.read(ask)).toMatchObject({ refused: 'deleted' })
  expect(xml(copy).replaceAll('b_1', 'b_a').replaceAll('b_2', 'b_b')).toEqual(output)
  expect(file.snapshotFor('viewer')).toEqual(bytes)
})
it('A09 keeps a blocked connector inspectable and computes the path when the obstruction moves [cap:BO-12]', () => {
  const file = open(true)
  const blocked = value(file.read(ask))
  expect(blocked.objects?.[0]?.edge?.unavailable).toContain('orthogonal route')
  expect(blocked.objects?.[0]?.edge?.route).toBeUndefined()
  expect(blocked).toMatchObject({
    objects: [{ id: edge.id, edge: { from: edge.from, to: edge.to } }],
  })
  const context = shelfContext()
  expect(
    file.request([{ edit: 'moveFrame', id: 'b_c', x: 120, y: 120 }], context, { now: context.now, fresh: 'no' }),
  ).not.toHaveProperty('refusal')
  const result = value(file.read(ask)).objects?.[0]?.edge
  expect(result?.unavailable).toBeUndefined()
  expect(result?.route?.points[0]).toEqual({ x: 80, y: 25 })
  expect(result?.route?.points.at(-1)).toEqual({ x: 220, y: 25 })
})
