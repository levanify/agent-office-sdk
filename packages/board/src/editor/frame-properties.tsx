import { useState, type ReactNode } from 'react'
import type { EditCommand } from '@office/core'
import { Press } from '@office/draw/editor'
import type { connectFrames } from '../edits/connectors/connect-frames.ts'
import type { reconnectFrames } from '../edits/connectors/reconnect-frames.ts'
import type { drawStroke } from '../edits/frames/draw-stroke.ts'
import type { setInkPoint } from '../edits/frames/set-ink-point.ts'
import type { insertPicture } from '../edits/frames/insert-picture.ts'
import type { resizePicture } from '../edits/frames/resize-picture.ts'
import type { arrangeFrames } from '../edits/frames/arrange-frames.ts'
import type { stackFrame } from '../edits/frames/stack-frame.ts'
import type { hideFrame } from '../edits/frames/hide-frame.ts'
import type { styleFrame } from '../edits/frames/style-frame.ts'
import type { addFrame } from '../edits/frames/add-frame.ts'
import type { lockFrame } from '../edits/frames/lock-frame.ts'
import type { moveFrame } from '../edits/frames/move-frame.ts'
import type { renameFrame } from '../edits/frames/rename-frame.ts'
import type { resizeLane } from '../edits/frames/resize-lane.ts'
import type { reparentFrame } from '../edits/frames/reparent-frame.ts'
import type { importFlow } from '../edits/frames/import-flow.ts'
import type { importDiagram } from '../edits/frames/import-diagram.ts'
import type { insertDiagram } from '../edits/frames/insert-diagram.ts'
import type { setCalendar } from '../edits/frames/set-calendar.ts'
import type { bindRecords } from '../edits/frames/bind-records.ts'
import type { addBranch } from '../edits/frames/add-branch.ts'
import type { moveBranch } from '../edits/frames/move-branch.ts'
import type { Region } from '../model/viewport.ts'
import type { Frame } from '../model/frame.ts'

export type WorldFrame = Pick<
  Frame,
  | 'id'
  | 'parent'
  | 'label'
  | 'locked'
  | 'width'
  | 'height'
  | 'style'
  | 'hidden'
  | 'artwork'
  | 'noteOwner'
  | 'branches'
  | 'entity'
  | 'binding'
  | 'calendar'
> & {
  readonly mapClip?: Region | undefined
  readonly x: number
  readonly y: number
}
export type Command = EditCommand<
  | typeof importFlow
  | typeof importDiagram
  | typeof insertDiagram
  | typeof bindRecords
  | typeof setCalendar
  | typeof addBranch
  | typeof moveBranch
  | typeof connectFrames
  | typeof reconnectFrames
  | typeof drawStroke
  | typeof setInkPoint
  | typeof insertPicture
  | typeof resizePicture
  | typeof addFrame
  | typeof lockFrame
  | typeof moveFrame
  | typeof renameFrame
  | typeof reparentFrame
  | typeof resizeLane
  | typeof arrangeFrames
  | typeof styleFrame
  | typeof stackFrame
  | typeof hideFrame
>
export interface Controls {
  readonly can: (edit: Command['edit']) => boolean
  readonly send: (edits: readonly Command[], message: string, since?: number) => boolean
}

interface Input extends Controls {
  readonly actor: string | undefined
  readonly frame: WorldFrame
  readonly frames: readonly WorldFrame[]
  readonly blocked: ReadonlySet<string>
}

export function FrameProperties({ frame, frames, blocked, send, can, actor }: Input): ReactNode {
  const { id, parent, locked } = frame
  const [label, setLabel] = useState(String(frame.label)),
    [x, setX] = useState(String(frame.x)),
    [y, setY] = useState(String(frame.y))
  const fixed = blocked.has(id) || locked,
    move = !fixed && can('moveFrame'),
    rename = !fixed && can('renameFrame')
  const edits: Command[] = []
  if (rename && label !== frame.label) edits.push({ edit: 'renameFrame', id, label })
  if (move && (Number(x) !== frame.x || Number(y) !== frame.y))
    edits.push({ edit: 'moveFrame', id, x: Number(x), y: Number(y) })
  return (
    <form
      className="ao-board-fields"
      aria-label="Frame properties"
      onSubmit={(event) => {
        event.preventDefault()
        if (edits.length > 0) send(edits, 'Update frame')
      }}
    >
      <label>
        Label
        <textarea
          rows={frame.style?.preset === 'note' ? 3 : 1}
          className="ao-input"
          aria-label="Frame label"
          maxLength={32767}
          value={label}
          disabled={!rename}
          onChange={(event) => setLabel(event.currentTarget.value)}
        />
      </label>
      {frame.noteOwner === undefined ? null : (
        <output aria-label="Note owner">Note owner · {frame.noteOwner === actor ? 'You' : frame.noteOwner}</output>
      )}
      <label>
        X
        <input
          className="ao-input"
          type="number"
          required
          step="any"
          aria-label="Frame X"
          value={x}
          disabled={!move}
          onChange={(event) => setX(event.currentTarget.value)}
        />
      </label>
      <label>
        Y
        <input
          className="ao-input"
          type="number"
          required
          step="any"
          aria-label="Frame Y"
          value={y}
          disabled={!move}
          onChange={(event) => setY(event.currentTarget.value)}
        />
      </label>
      {move || rename ? (
        <button className="ao-press" data-look="main" type="submit" disabled={edits.length === 0}>
          Apply frame
        </button>
      ) : null}
      <label>
        Parent
        <select
          className="ao-input"
          aria-label="Parent frame"
          disabled={fixed || !can('reparentFrame')}
          value={parent ?? ''}
          onChange={(event) => {
            const target = event.currentTarget.value
            send([{ edit: 'reparentFrame', id, parent: target === '' ? null : target }], 'Change parent frame')
          }}
        >
          <option value="">Canvas</option>
          {frames
            .filter((item) => item.id !== id)
            .map((item) => (
              <option key={item.id} value={item.id} disabled={item.locked || blocked.has(item.id)}>
                {item.label === '' ? item.id : item.label}
              </option>
            ))}
        </select>
      </label>
      {blocked.has(id) ? (
        <span>Parent locked</span>
      ) : can('lockFrame') ? (
        <Press
          says={locked ? 'Unlock frame' : 'Lock frame'}
          look="plain"
          onPress={() => {
            send([{ edit: 'lockFrame', id, locked: !locked }], locked ? 'Unlock frame' : 'Lock frame')
          }}
        />
      ) : locked ? (
        <span>Locked</span>
      ) : null}
    </form>
  )
}

export function newFrame(center: { readonly x: number; readonly y: number }, count: number): Command {
  const width = 240,
    height = 140
  return {
    edit: 'addFrame',
    x: center.x - width / 2,
    y: center.y - height / 2,
    width,
    height,
    label: 'Frame ' + String(count + 1),
    clip: true,
  }
}

export function middle(frame: WorldFrame | undefined) {
  return frame === undefined ? { x: 0, y: 0 } : { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 }
}
