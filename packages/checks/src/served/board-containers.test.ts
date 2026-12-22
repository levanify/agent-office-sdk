import { readFile } from 'node:fs/promises'
import { boards, scene, vector, type BoardEdit } from '@office/board'
import { isRefusal, type Context, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { attribute, child, childrenOf, readXml, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { z } from 'zod'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
const base = {
  id: 'b_outer',
  parent: null,
  x: 50,
  y: -100,
  width: 200,
  height: 100,
  clip: true,
  label: 'Start',
  locked: false,
}
const sample = { version: 1, title: 'Geometry', frames: [base] }
const encode = (data: unknown) => new TextEncoder().encode(JSON.stringify(data))
const decode = (bytes: Uint8Array) => new TextDecoder('utf8', { fatal: true }).decode(bytes)

it('A01 A02 exports an edited container and its clipped child to an independent Board snapshot and SVG [cap:BO-02] [cap:CMD-BOARD-ADD-FRAME] [cap:CMD-BOARD-RENAME-FRAME] [cap:CMD-BOARD-MOVE-FRAME] [cap:CMD-BOARD-REPARENT-FRAME]', async () => {
  const host = {
    context: (): Context => ({
      now: '2026-01-01T00:00:00Z',
      author: 'u_1',
      ids: { next: () => 'detail' },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
  const file = value(boards.open(encode(sample), host))
  const before = value(file.save())
  const change = [
    { edit: 'addFrame', x: 200, y: -40, width: 120, height: 60, label: 'Plan', clip: true },
    { edit: 'renameFrame', id: 'b_detail', label: 'A & B' },
    { edit: 'reparentFrame', id: 'b_detail', parent: base.id },
    { edit: 'moveFrame', id: base.id, x: -20, y: 10 },
  ] satisfies BoardEdit[]
  value(file.edit(change))
  const bytes = value(file.save())
  const expected = {
    ...sample,
    frames: [
      { ...base, x: -20, y: 10 },
      { ...base, id: 'b_detail', parent: base.id, label: 'A & B', x: 150, y: 60, width: 120, height: 60 },
    ],
  }
  expect(z.json().parse(JSON.parse(decode(bytes)))).toEqual(expected)
  const other = value(boards.open(bytes, host))
  expect(scene(other.reader).map(({ id, x, y, paint }) => ({ id, x, y, paint }))).toEqual([
    { id: base.id, x: -20, y: 10, paint: { left: -20, top: 10, right: 180, bottom: 110 } },
    { id: 'b_detail', x: 130, y: 70, paint: { left: 130, top: 70, right: 180, bottom: 110 } },
  ])
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const exported = value(vector(other.reader, { x: -30, y: 0, width: 400, height: 200 }, fonts))
  expect(exported.warnings).toEqual([])
  const svg = readXml(decode(exported.bytes))
  expect(
    childrenOf(svg, 'g').map((group) => [attribute(group, 'transform'), attribute(group, 'clip-path'), textOf(group)]),
  ).toEqual([
    ['translate(10 10)', 'url(#b_outer)', 'Start'],
    ['translate(160 70)', 'url(#b_detail)', 'A & B'],
  ])
  expect(
    childrenOf(child(svg, 'defs'), 'clipPath').map((clip) => [attribute(clip, 'id'), child(clip, 'rect')?.attributes]),
  ).toEqual([
    ['b_outer', { x: '0', y: '0', width: '200', height: '100' }],
    ['b_detail', { x: '0', y: '0', width: '50', height: '40' }],
  ])
  value(file.undo())
  expect(value(file.save())).toEqual(before)
  expect(value(other.save())).toEqual(bytes)
  value(file.redo())
  expect(value(file.save())).toEqual(bytes)
  expect(file.edit([{ edit: 'reparentFrame', id: base.id, parent: 'b_detail' }])).toHaveProperty('refused', 'invalid')
  expect(value(file.save())).toEqual(bytes)
  file.dispose()
  other.dispose()
})
