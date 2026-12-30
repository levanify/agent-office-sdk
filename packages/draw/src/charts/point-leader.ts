import { child, childrenOf, flagAt } from '@office/ooxml'
import type { Frame, Instruction } from '../model/drawing.ts'
import type { Labels } from './chart-spec.ts'
import type { ReadyLabel, Asked, LabelPainter } from './draw-data-labels.ts'
import { strokeOf, type LookPainter } from './paint-looks.ts'
import { themeShade } from './theme-colours.ts'

export function pointLeader(
  settings: Labels | undefined,
  label: ReadyLabel,
  point: Asked,
  looks: LookPainter,
  whole: Frame,
  labels: LabelPainter,
): readonly Instruction[] {
  if (settings === undefined || !label.moved) return labels.draw(label)
  const extensions = settings.kept.flatMap((e) => (e.name === 'c:extLst' ? childrenOf(e, 'c:ext') : []))
  const request =
    extensions.map((e) => child(e, 'c15:showLeaderLines')).find((e) => e !== undefined) ??
    settings.kept.find((e) => e.name === 'c:showLeaderLines')
  if (request === undefined || flagAt(request, 'val') === false) return labels.draw(label)
  const style =
    extensions.map((e) => child(e, 'c15:leaderLines')).find((e) => e !== undefined) ??
    settings.kept.find((e) => e.name === 'c:leaderLines')
  const stroke = strokeOf(child(style, 'c:spPr'), looks.theme, { line: themeShade('tx1', looks.theme), width: 1 })
  if (stroke === undefined) return labels.draw(label)
  if (label.turn !== 0) {
    looks.note('Leader lines for rotated point labels are left out')
    return labels.draw(label)
  }
  const { at, written } = label
  const center = at.x + ((at.across === 'start' ? 1 : at.across === 'end' ? -1 : 0) * written.width) / 2
  const y = at.y + ((at.down === 'start' ? 1 : at.down === 'end' ? -1 : 0) * written.height) / 2
  const halfWidth = written.width / 2 + 3,
    halfHeight = written.height / 2 + 1.8
  const x = Math.min(center, whole.x + whole.width - halfWidth)
  const text = labels.draw({ ...label, at: { ...at, x: at.x + x - center } })
  const dx = point.x - x,
    dy = point.y - y
  if (Math.abs(dx) <= halfWidth && Math.abs(dy) <= halfHeight) return text
  const start = 'M' + point.x + ' ' + point.y
  if (Math.abs(dx) > halfWidth) {
    const side = x + Math.sign(dx) * halfWidth
    const elbow = side + Math.sign(dx) * Math.min(4.5, Math.abs(point.x - side))
    return [{ kind: 'path', path: start + 'L' + elbow + ' ' + y + 'L' + side + ' ' + y, stroke }, ...text]
  }
  return [{ kind: 'path', path: start + 'L' + x + ' ' + (y + Math.sign(dy) * halfHeight), stroke }, ...text]
}
