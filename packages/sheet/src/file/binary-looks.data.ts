import type { Alignment, Fill, Line } from '../model/style.ts'

export const underline = ['none', 'single', 'double'] as const
export const raised = ['none', 'superscript', 'subscript'] as const
export const fills: readonly Fill['pattern'][] = [
  'none',
  'solid',
  'mediumGray',
  'darkGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gray125',
  'gray0625',
]
export const lines: readonly Line['kind'][] = [
  'none',
  'thin',
  'medium',
  'dashed',
  'dotted',
  'thick',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
]
export const across: readonly Alignment['across'][] = [
  'general',
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
]
export const down: readonly Alignment['down'][] = ['top', 'center', 'bottom', 'justify', 'distributed']
