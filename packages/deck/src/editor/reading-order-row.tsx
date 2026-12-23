import type { ReactNode } from 'react'
import { Press, usePart } from '@office/draw/editor'
import { shapesRead } from '../model/reading-order.ts'
import type { Open } from './panel-fields.tsx'
import { arrangeShapes } from './raw-edits.ts'

export function ReadingOrderRow({ view }: Open): ReactNode {
  const { shapes, canEdit } = usePart(view.followers, 'state', () => view.look),
    { entry, deck } = view,
    [chosen] = shapes
  if (entry === undefined || chosen === undefined || shapes.length > 1) return null
  const all = shapesRead(deck.tree(entry.path)),
    seat = all.find((s) => s.id === chosen.id)?.seat,
    peers = all.filter((s) => s.seat.group === seat?.group).map((s) => s.id),
    now = peers.findIndex((id) => id === chosen.id)
  if (now < 0 || peers.length < 2) return null
  const move = (by: 1 | -1): void => {
    const next = peers.filter((_, i) => i !== now)
    next.splice(now + by, 0, ...peers.slice(now, now + 1))
    view.edit([arrangeShapes(next.map(view.addressOf), { read: 'listed' })], 'Change the reading order')
  }
  return (
    <div role="group" aria-label="Reading order">
      <p className="ao-quiet" role="status">
        Read aloud {now + 1} of {peers.length}
      </p>
      <div className="ao-halves">
        <Press
          says="Read earlier"
          look="plain"
          off={!canEdit || now === 0}
          onPress={() => {
            move(-1)
          }}
        />
        <Press
          says="Read later"
          look="plain"
          off={!canEdit || now === peers.length - 1}
          onPress={() => {
            move(1)
          }}
        />
      </div>
    </div>
  )
}
