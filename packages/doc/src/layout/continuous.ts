import type { Section } from '../model/flow.ts'
import type { LaidPage } from './paginate.ts'
import type { StripSource } from './strip-source.ts'
import { placedDown, type Strip } from './strips.ts'

const sliceHeight = 1200
export function* continuous(section: Section, strips: StripSource, width: number): Generator<LaidPage, undefined> {
  let at = 0, index = 0
  do {
    const lines: Strip[] = []
    let used = 0
    while (used < sliceHeight) {
      const strip = strips.get(at)
      if (strip === undefined) break
      lines.push(strip)
      used += strip.before + strip.height
      at++
    }
    const { placed } = placedDown(lines), height = Math.max(1, used)
    const queue = { strips, at, feet: [], rest: undefined }
    const filled = { placed, height, queue, feet: undefined, ended: undefined }
    const shape = { width, height, left: 0, right: 0, top: 0, bottom: 0, footer: 0, header: 0, columns: [{ width, after: 0 }], line: false }
    yield {
      continuous: true, shape, section, number: ++index, label: '', top: 0, bottom: height, first: index === 1, empty: placed.length === 0,
      regions: [{ columns: [{ x: 0, width, filled }], top: 0, height, line: false }],
      limits: ['Use print layout for sections, running stories, notes, live page fields and page-anchored objects'],
    }
  } while (strips.get(at) !== undefined)
}
