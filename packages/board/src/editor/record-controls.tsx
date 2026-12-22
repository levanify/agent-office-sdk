import type { ReactNode } from 'react'
import type { FrameReply } from '@office/core'
import type { Controls, WorldFrame } from './frame-properties.tsx'

export type RecordView = (options: {
  readonly frame: string
  readonly revision: number
  readonly binding: FrameReply['binding']
  readonly bind: ((value: NonNullable<FrameReply['binding']> | null) => void) | undefined
}) => ReactNode
interface Input extends Controls {
  readonly active: WorldFrame | undefined
  readonly view: RecordView | undefined
  readonly frames: readonly WorldFrame[]
  readonly blocked: ReadonlySet<string>
  readonly revision: number
}
export function RecordControls({ active, view, frames, blocked, revision, can, send }: Input): ReactNode {
  if (!view || !active) return null
  const editable = can('bindRecords') && !active.locked && !blocked.has(active.id)
  if (!editable && !active.binding) return null
  const hidden = new Set<string>()
  for (const item of frames) if (item.hidden || (item.parent !== null && hidden.has(item.parent))) hidden.add(item.id)
  if (hidden.has(active.id)) return null
  const id = active.id
  return view({
    frame: id,
    revision,
    binding: active.binding,
    bind: editable
      ? (binding) => {
          send([{ edit: 'bindRecords', id, binding }], binding ? 'Attach table' : 'Detach table', revision)
        }
      : undefined,
  })
}
