import type { BodySettings } from './read-body.ts'

export const writingModes = ['horizontal', 'vertical', 'vertical270'] as const
export const nativeMode = { horizontal: 'horz', vertical: 'vert', vertical270: 'vert270' } as const
export function writingMode(settings: BodySettings | undefined) {
  if (settings?.stacked) return 'stacked'
  if (settings?.turn === 90) return 'vertical'
  if (settings?.turn === 270) return 'vertical270'
  return 'horizontal'
}
