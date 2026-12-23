import type { ReactNode } from 'react'
import type { FrameReply } from '@office/core'
import type { Controls, WorldFrame, Command } from './frame-properties.tsx'

export type RecordView = (options: {
  readonly frame: string
  readonly revision: number
  readonly calendar: FrameReply['calendar']
  readonly schedule: ((value: Extract<Command, { readonly edit: 'setCalendar' }>['calendar']) => void) | undefined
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
  const enabled = !active.locked && !blocked.has(active.id)
  const editable = can('bindRecords') && enabled
  const schedule = can('setCalendar') && enabled
  if (!editable && !schedule && !active.binding && !active.calendar) return null
  const hidden = new Set<string>()
  for (const item of frames) if (item.hidden || (item.parent !== null && hidden.has(item.parent))) hidden.add(item.id)
  if (hidden.has(active.id)) return null
  const id = active.id
  return view({
    frame: id,
    revision,
    binding: active.binding,
    calendar: active.calendar,
    schedule: schedule
      ? (calendar) => {
          send([{ edit: 'setCalendar', id, calendar }], calendar ? 'Save schedule' : 'Remove schedule', revision)
        }
      : undefined,
    bind: editable
      ? (binding) => {
          send([{ edit: 'bindRecords', id, binding }], binding ? 'Attach table' : 'Detach table', revision)
        }
      : undefined,
  })
}
