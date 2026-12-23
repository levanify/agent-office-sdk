import { bytesOf, Cursor, kinds, ofKind, recordsIn, type OldRecord, type Room, damaged } from './ppt-records.ts'
import { ids, numberIn, propertiesOf, type OldProperties } from './ppt-properties.ts'
import { linkNumber, textBlocks, textOf, type OldText } from './ppt-text.ts'

export interface OldFrame {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}
export interface OldShape {
  readonly number: number
  readonly kind: number
  readonly own: OldProperties
  readonly master: number | undefined
  readonly frame: OldFrame
  readonly inside: OldFrame | undefined
  readonly flipH: boolean
  readonly flipV: boolean
  readonly placeholder: number | undefined
  readonly text: OldText | undefined
  readonly link: number | undefined
  readonly embedded: boolean
  readonly moves: boolean
  readonly members: readonly OldShape[]
}
export interface OldDrawing {
  readonly shapes: readonly OldShape[]
  readonly background: OldProperties | undefined
}
const mostDeep = 24
const flags: Readonly<Record<'patriarch' | 'deleted' | 'embedded' | 'flipH' | 'flipV' | 'background', number>> = {
  patriarch: 0x4,
  deleted: 0x8,
  embedded: 0x10,
  flipH: 0x40,
  flipV: 0x80,
  background: 0x400,
}
const sideBySide = ({ data }: OldRecord): OldFrame => {
  const cursor = new Cursor(data),
    [left, top, right, bottom] = [cursor.whole(), cursor.whole(), cursor.whole(), cursor.whole()]
  return { left, top, right, bottom }
}
function anchorOf(record: OldRecord): OldFrame {
  const cursor = new Cursor(record.data),
    read = record.data.byteLength >= 16 ? cursor.whole : cursor.signed,
    [top, left, right, bottom] = [read(), read(), read(), read()]
  return { left, top, right, bottom }
}
const nowhere: Readonly<OldFrame> = { left: 0, top: 0, right: 0, bottom: 0 }
interface Seen {
  readonly shape: OldShape
  readonly flags: number
}
interface Around {
  readonly outline: readonly OldText[]
  readonly room: Room
}
function shapeOf(record: OldRecord, { outline, room }: Around, members: readonly OldShape[] = []): Seen {
  room.take(1)
  const all = recordsIn(record),
    atom = ofKind(all, kinds.shapeAtom)
  if (atom === undefined || atom.data.byteLength < 8) throw damaged('A shape has no number')
  const client = ofKind(all, kinds.clientData),
    data = client === undefined || client.version !== 0xf ? [] : recordsIn(client),
    box = ofKind(all, kinds.textBox),
    words = box === undefined ? [] : recordsIn(box),
    reference = ofKind(words, kinds.outlineText),
    [block] = textBlocks(words),
    child = ofKind(all, kinds.childAnchor),
    anchor = ofKind(all, kinds.anchor),
    frame = ofKind(all, kinds.groupFrame),
    own = propertiesOf(all),
    holder = ofKind(data, kinds.placeholder),
    of = atom.data.getUint32(4, true)
  return {
    flags: of,
    shape: {
      number: atom.data.getUint32(0, true),
      kind: atom.instance,
      own,
      master: numberIn([own], ids.master),
      frame: child !== undefined ? sideBySide(child) : anchor !== undefined ? anchorOf(anchor) : nowhere,
      inside: frame === undefined ? undefined : sideBySide(frame),
      flipH: (of & flags.flipH) !== 0,
      flipV: (of & flags.flipV) !== 0,
      placeholder: holder === undefined ? undefined : bytesOf(holder)[4],
      text:
        reference !== undefined && reference.data.byteLength >= 4
          ? outline[reference.data.getInt32(0, true)]
          : block === undefined
            ? undefined
            : textOf(block, room),
      link: linkNumber(data.find((r) => r.type === kinds.action && r.instance === 0)),
      embedded: (of & flags.embedded) !== 0,
      moves: data.some((r) => r.type === kinds.animation),
      members,
    },
  }
}
function within(group: OldRecord, around: Around, depth: number): readonly Seen[] {
  if (depth > mostDeep) throw damaged('Its groups are nested too deeply')
  return recordsIn(group).flatMap((record): readonly Seen[] => {
    if (record.type === kinds.shape) return [shapeOf(record, around)]
    if (record.type !== kinds.shapeGroup) return []
    const [frame] = recordsIn(record)
    if (frame?.type !== kinds.shape) return []
    const [, ...members] = within(record, around, depth + 1)
    return [
      shapeOf(
        frame,
        around,
        members.filter(isThere).map((m) => m.shape),
      ),
    ]
  })
}
const isThere = (seen: Seen): boolean => (seen.flags & (flags.deleted | flags.background | flags.patriarch)) === 0

export function drawingOf(slide: readonly OldRecord[], around: Around): OldDrawing {
  const drawing = ofKind(slide, kinds.drawing),
    inside = drawing === undefined ? undefined : ofKind(recordsIn(drawing), kinds.slideDrawing),
    all = inside === undefined ? [] : recordsIn(inside),
    group = ofKind(all, kinds.shapeGroup),
    loose = ofKind(all, kinds.shape)
  return {
    shapes:
      group === undefined
        ? []
        : within(group, around, 0)
            .filter(isThere)
            .map((s) => s.shape),
    background: loose === undefined ? undefined : propertiesOf(recordsIn(loose)),
  }
}
