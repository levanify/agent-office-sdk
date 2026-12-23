import { readFile } from 'node:fs/promises'
import { boards, copyBoard, vector } from '@office/board'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { everyElement, readXml, textOfBytes } from '@office/ooxml'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
function value<T>(r: T | Refusal): T {
  if (isRefusal(r)) throw Error(r.message)
  return r
}
const now = '2026-12-19T00:00:00Z',
  settle = { now, fresh: 'no' } as const
const ask = { what: 'object', role: 'viewer', place: 'b_1', after: undefined, limit: 1 } as const
const note = {
  edit: 'styleFrame',
  id: 'b_1',
  preset: 'note',
  size: 16,
  fill: '#ffdd66',
  colour: '#224466',
  bold: false,
  italic: false,
} as const
const bounds = { width: 96, height: 172 }
const claim = { ...note, note: { ...bounds, owner: 'self' } } as const
const release = { ...note, note: { ...bounds, owner: 'clear' } }
function setup() {
  let next = 0
  const context = () => ({
    author: 'u_alice',
    now,
    ids: { next: () => String(++next) },
    linked: () => undefined,
    upload: () => undefined,
  })
  const provider = boardFrames({ layout: true })
  const file = provider.open(provider.empty('Planning'))
  const frame = {
    edit: 'addFrame',
    label: 'Annual review with the team',
    x: 0,
    y: 0,
    width: 350,
    height: 170,
    clip: true,
  }
  expect(file.request([frame, note], context(), settle)).not.toHaveProperty('refusal')
  return { file, context, provider }
}
it('A02 F09 resizes and attributes a Board note, reflows the SVG and removes attribution from a new template [cap:BO-13] [cap:CMD-BOARD-STYLE-FRAME]', async () => {
  const { file, context, provider } = setup()
  const before = file.snapshotFor('viewer')
  expect(file.request([claim], context(), settle)).not.toHaveProperty('refusal')
  const saved = file.snapshotFor('viewer')
  const reopened = provider.open(saved)
  expect(reopened.read(ask)).toMatchObject({ objects: [{ id: 'b_1', frame: { ...bounds, noteOwner: 'u_alice' } }] })
  const fonts = await loadFonts((name) => readFile(new URL('../../../draw/fonts/' + name, import.meta.url)))
  const lines = (data: Uint8Array) => {
    const board = value(boards.open(data, { context }))
    const output = value(vector(board.reader, { x: 0, y: 0, width: 400, height: 200 }, fonts))
    return [...everyElement(readXml(textOfBytes(output.bytes)))].filter((e) => e.name === 'text').length
  }
  expect(lines(saved)).toBeGreaterThan(lines(before))
  for (const template of [undefined, { tags: ['Review'] }]) {
    const copy = value(copyBoard(saved, 'New', () => 'other', template))
    expect(textOfBytes(copy)).not.toContain('u_alice')
    expect(lines(copy)).toEqual(lines(saved))
  }
  const session = value(boards.open(before, { context }))
  value(session.edit([claim]))
  expect(session.save()).toEqual(saved)
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(saved)
})
it('A08 allows another editor to restyle a note but refuses to take or clear its attribution [cap:BO-13] [cap:CMD-BOARD-STYLE-FRAME]', () => {
  const { file, context } = setup()
  expect(file.request([claim], context(), settle)).not.toHaveProperty('refusal')
  const other = { ...context(), author: 'u_bob' }
  expect(file.request([{ ...note, fill: '#112233' }], other, settle)).not.toHaveProperty('refusal')
  expect(file.read(ask)).toMatchObject({
    objects: [{ frame: { ...bounds, noteOwner: 'u_alice', style: { fill: '#112233' } } }],
  })
  const before = file.snapshotFor('viewer')
  for (const invalid of [
    claim,
    release,
    { ...claim, preset: 'diamond' },
    { ...note, note: { ...bounds, width: 0 } },
    { ...note, note: { ...bounds, owner: 'u_alice' } },
  ]) {
    expect(file.request([{ edit: 'renameFrame', id: 'b_1', label: 'Bad' }, invalid], other, settle)).toHaveProperty(
      'refusal',
    )
    expect(file.snapshotFor('viewer')).toEqual(before)
  }
  expect(file.request([release], context(), settle)).not.toHaveProperty('refusal')
  expect(file.request([claim], other, settle)).not.toHaveProperty('refusal')
  expect(file.read(ask)).toMatchObject({ objects: [{ frame: { noteOwner: 'u_bob' } }] })
})
