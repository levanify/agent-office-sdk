import { isRefusal, placeFrom, record, refuse, type NonEmpty, type Touch } from '@office/core'
import { z } from 'zod'
import { ancestry, frame, label, origin, position, type Board, type BoardReader, type Frame, type FrameId } from './frame.ts'
import { objectId } from './spatial-index.ts'

export const create = record({ kind: z.literal('create'), item: frame })
export const relocate = record({ kind: z.literal('position'), id: objectId, before: position, after: position })
export const rename = record({ kind: z.literal('label'), id: objectId, before: label, after: label })
export const lock = record({ kind: z.literal('locked'), id: objectId, before: z.boolean(), after: z.boolean() })
export const change = z.discriminatedUnion('kind', [create, record({ kind: z.literal('remove'), item: frame }), relocate, rename, lock])
export type Change = z.output<typeof change>
export function locate(state: BoardReader, item: Frame, parent: FrameId | null, world: { readonly x: number; readonly y: number }) {
  const chain = ancestry(state, parent, item.id)
  if (isRefusal(chain)) return chain
  const offset = origin(chain)
  const after = position.safeParse({ parent, x: world.x - offset.x, y: world.y - offset.y })
  if (!after.success) return refuse('invalid', 'Choose a position closer to the parent origin')
  const { x, y, id } = item
  return relocate.parse({ kind: 'position', id, before: { x, y, parent: item.parent }, after: after.data })
}

const stale = () => refuse('changed_since', 'Read the current frame before changing it')
export function checkFrame(state: BoardReader, edit: Change) {
  if (edit.kind === 'create') {
    if (edit.item.parent !== null || edit.item.locked) return refuse('invalid', 'Create an unlocked root frame')
    if (state.frames.has(edit.item.id)) return stale()
    return undefined
  }
  const id = edit.kind === 'remove' ? edit.item.id : edit.id
  const item = state.frames.get(id)
  if (item === undefined) return refuse('deleted', 'Choose an existing frame')
  const chain = ancestry(state, item.parent)
  if (isRefusal(chain)) return chain
  if ((item.locked && edit.kind !== 'locked') || chain.some(p => p.locked)) return refuse('locked', 'Unlock the containing frame first')
  switch (edit.kind) {
    case 'remove':
      if (JSON.stringify(item) !== JSON.stringify(edit.item) || Array.from(state.frames.values()).some(p => p.parent === id)) return stale()
      break
    case 'locked':
    case 'label':
      if (item[edit.kind] !== edit.before) return stale()
      break
    case 'position': {
      if (item.parent !== edit.before.parent || item.x !== edit.before.x || item.y !== edit.before.y) return stale()
      const parents = ancestry(state, edit.after.parent, id)
      if (isRefusal(parents)) return parents
      if (parents.some(p => p.locked)) return refuse('locked', 'Unlock the new parent first')
    }
  }
  return undefined
}

export function frameTouches(state: BoardReader, edit: Change): NonEmpty<Touch> {
  if ('item' in edit) return [{ writes: placeFrom(edit.item.id), what: 'existence' }]
  const touches: Touch[] = []
  const parents = new Set<FrameId>()
  for (const start of [state.frames.get(edit.id)?.parent, edit.kind === 'position' ? edit.after.parent : null]) {
    let id = start
    while (id !== undefined && id !== null && !parents.has(id)) {
      parents.add(id)
      touches.push({ uses: placeFrom(id + '/position'), what: 'content' }, { uses: placeFrom(id + '/locked'), what: 'content' })
      id = state.frames.get(id)?.parent
    }
  }
  if (edit.kind !== 'locked') touches.push({ uses: placeFrom(edit.id + '/locked'), what: 'content' })
  return [{ writes: placeFrom(edit.id + '/' + edit.kind), what: 'content' }, ...touches]
}

export function applyFrame(state: Board, edit: Change): Change {
  if (edit.kind === 'create') {
    state.frames.set(edit.item.id, edit.item)
    return { kind: 'remove', item: edit.item }
  }
  if (edit.kind === 'remove') {
    state.frames.delete(edit.item.id)
    return { kind: 'create', item: edit.item }
  }
  const item = state.frames.get(edit.id)
  if (item === undefined) throw new Error('Missing checked frame')
  const patch = edit.kind === 'position' ? edit.after : { [edit.kind]: edit.after }
  state.frames.set(item.id, Object.freeze({ ...item, ...patch }))
  return change.parse({ ...edit, before: edit.after, after: edit.before })
}
