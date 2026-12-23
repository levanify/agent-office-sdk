import type { OldFile } from './file-head.ts'
import {
  drawnKinds,
  drawnSettings,
  recordAt,
  recordsIn,
  type DrawnRecord,
  type DrawnSettings,
} from './drawn-records.ts'
import { PictureStore } from './stored-picture.ts'
import type { ReadingRoom } from './reading-room.ts'
import { plexIn, type Stream } from './stream.ts'

export interface Frame {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}
export interface DrawnShape {
  readonly outline: number
  readonly settings: DrawnSettings
  readonly frame: Frame
}
export interface Floating {
  readonly shape: number
  readonly frame: Frame
  readonly flags: number
}
interface Folder {
  readonly record: DrawnRecord
  readonly isGroup: boolean
}
const deepest = 12,
  shapeSteps = 200,
  mostShapes = 10_000
const frameAt = (part: Stream): Frame | undefined =>
  part.holds(0, 16)
    ? { left: part.integer(0), top: part.integer(4), right: part.integer(8), bottom: part.integer(12) }
    : undefined
const within = (own: Frame, group: Frame, target: Frame): Frame => {
  const across = group.right === group.left ? 0 : (target.right - target.left) / (group.right - group.left),
    down = group.bottom === group.top ? 0 : (target.bottom - target.top) / (group.bottom - group.top)
  return {
    left: Math.round(target.left + (own.left - group.left) * across),
    top: Math.round(target.top + (own.top - group.top) * down),
    right: Math.round(target.left + (own.right - group.left) * across),
    bottom: Math.round(target.top + (own.bottom - group.top) * down),
  }
}
export function floatingIn(
  file: OldFile,
  part: 'floating' | 'floatingInHeaders',
  start: number,
): ReadonlyMap<number, Floating> {
  const plex = plexIn(file.table(part), 26)
  return new Map(
    Array.from({ length: plex.count }, (_, i): readonly [number, Floating] => {
      const about = plex.data(i),
        frame = {
          left: about.integer(4),
          top: about.integer(8),
          right: about.integer(12),
          bottom: about.integer(16),
        }
      return [start + (plex.at[i] ?? 0), { shape: about.long(0), frame, flags: about.word(20) }]
    }),
  )
}
export class OldDrawings {
  readonly pictures: PictureStore
  readonly #folders = new Map<number, Folder>()
  readonly #room: ReadingRoom
  constructor(file: OldFile) {
    this.#room = file.room
    const part = file.table('drawings'),
      shared = recordAt(part, 0)
    this.pictures = new PictureStore(file, shared?.body)
    for (let at = shared?.end ?? part.length; part.holds(at, 9);) {
      const drawing = recordAt(part, at + 1)
      if (drawing === undefined) break
      this.#keep(recordsIn(drawing.body), 0)
      at = drawing.end
    }
  }
  #keep(records: readonly DrawnRecord[], depth: number): void {
    for (const record of records) {
      if (this.#folders.size >= mostShapes || depth > deepest) return
      if (record.kind === drawnKinds.shapeFolder) this.#add(record, record, false)
      if (record.kind !== drawnKinds.groupFolder) continue
      const inside = recordsIn(record.body),
        [head] = inside
      if (head?.kind === drawnKinds.shapeFolder && depth > 0) this.#add(head, record, true)
      this.#keep(inside.slice(1), depth + 1)
    }
  }
  #add(head: DrawnRecord, record: DrawnRecord, isGroup: boolean): void {
    const shape = recordsIn(head.body).find((r) => r.kind === drawnKinds.shape)
    if (shape?.body.holds(0, 4) === true) this.#folders.set(shape.body.long(0), { record, isGroup })
  }
  shapesOf({ shape, frame }: Floating): readonly DrawnShape[] {
    this.#room.steps(shapeSteps)
    const folder = this.#folders.get(shape)
    if (folder === undefined) return []
    this.#folders.delete(shape)
    return folder.isGroup ? this.#inGroup(folder.record, frame, 0) : this.#shape(recordsIn(folder.record.body), frame)
  }
  #shape(records: readonly DrawnRecord[], frame: Frame): readonly DrawnShape[] {
    const shape = records.find((r) => r.kind === drawnKinds.shape)
    return shape === undefined ? [] : [{ outline: shape.extra, settings: drawnSettings(records), frame }]
  }
  #inGroup(group: DrawnRecord, frame: Frame, depth: number): readonly DrawnShape[] {
    const [head, ...rest] = recordsIn(group.body),
      room = recordsIn(head?.body ?? group.body).find((r) => r.kind === drawnKinds.groupFrame),
      inside = room === undefined ? undefined : frameAt(room.body)
    if (inside === undefined || depth > deepest) return []
    return rest.flatMap((record): readonly DrawnShape[] => {
      this.#room.steps(shapeSteps)
      const isGroup = record.kind === drawnKinds.groupFolder
      if (!isGroup && record.kind !== drawnKinds.shapeFolder) return []
      const own = recordsIn(isGroup ? (recordsIn(record.body)[0]?.body ?? record.body) : record.body),
        place = own.find((r) => r.kind === drawnKinds.inGroup),
        at = place === undefined ? undefined : frameAt(place.body),
        target = at === undefined ? frame : within(at, inside, frame)
      return isGroup ? this.#inGroup(record, target, depth + 1) : this.#shape(own, target)
    })
  }
}
