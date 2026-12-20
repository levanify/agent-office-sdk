import { value } from './assembled.ts'
import type { Plot } from './chart-spec.ts'

type Dots = Extract<Plot, { readonly kind: 'dots' }>
export const bubbleSizes = ['area', 'diameter'] as const
export interface BubbleSizing {
  readonly bubbleSize: (typeof bubbleSizes)[number]
  readonly bubbleScale: number
}

export function bubbleSizing(plot: Dots): BubbleSizing {
  const width = plot.kept.some((e) => e.name === 'c:sizeRepresents' && e.attributes['val'] === 'w')
  return { bubbleSize: width ? 'diameter' : 'area', bubbleScale: plot.scale ?? 100 }
}

export function sizedBubbles(plot: Dots, size: BubbleSizing['bubbleSize'] | undefined, scale: number | undefined): Dots {
  const kept = size === undefined ? plot.kept : [...plot.kept.filter((e) => e.name !== 'c:sizeRepresents'), value('c:sizeRepresents', size === 'diameter' ? 'w' : 'area')]
  return { ...plot, kept, scale: scale ?? plot.scale }
}
