import { mapElements, withAttributes, type Element } from '@office/ooxml'
import type { BlockKind } from './chart-spec.ts'

type Room = Readonly<Record<string, string>>
const besideCorner: Readonly<Record<string, string>> = { wrap: 'none' },
  inMiddle: Readonly<Record<string, string>> = {
    vertOverflow: 'overflow',
    horzOverflow: 'overflow',
    wrap: 'none',
    lIns: '0',
    tIns: '0',
    rIns: '0',
    bIns: '0',
    anchor: 'ctr',
    anchorCtr: '1',
  }
const rooms: Readonly<Record<BlockKind, Readonly<Record<string, string>>>> = {
  funnel: {},
  treemap: besideCorner,
  sunburst: inMiddle,
}
const isRoom = ({ attributes, children }: Element, room: Room): boolean =>
  children.length === 0 &&
  Object.keys(attributes).length === Object.keys(room).length &&
  Object.entries(room).every(([name, said]) => attributes[name] === said)
const settingsOf = (label: Element, change: (settings: Element) => Element): Element =>
  mapElements(label, (e) => (e.name === 'a:bodyPr' ? change(e) : e))

export const withRoom = (labels: Element, kind: BlockKind): Element =>
  mapElements(labels, (label) =>
    label.name === 'cx:dataLabel'
      ? settingsOf(label, (e) => (isRoom(e, {}) ? withAttributes(e, rooms[kind]) : e))
      : label,
  )
export const withoutRoom = (label: Element, kind: BlockKind): Element =>
  settingsOf(label, (e) => (isRoom(e, rooms[kind]) ? { ...e, attributes: {} } : e))
