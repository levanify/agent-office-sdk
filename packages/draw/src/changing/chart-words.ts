import { z } from 'zod'
import { refuse, type Refusal } from '@office/core'
import { labelContents, labelPlaces } from '../charts/chart-spec.ts'
import { ChartColour, isColour, type Colour } from '../charts/looks.ts'

export const ChartAt = z.string().min(1).max(2_000).describe('The chart, such as "Slide 3/Chart 2", or its ID')
export const SeriesRef = z.union([z.string().max(2_000), z.int().min(1).max(255)]).describe('The name of the series, or its number, 1 for the first')
export const PointRef = z.union([z.string().max(2_000), z.int().min(1).max(1_048_576)]).describe('The label of the point, such as "2024", or its number, 1 for the first')
export const Words = z.strictObject({ size: z.number().min(1).max(400).optional(), bold: z.boolean().optional(), italic: z.boolean().optional(), colour: ChartColour.optional(), font: z.string().min(1).max(200).optional() })
export const LabelLook = z.strictObject({
  shows: z.array(z.enum(labelContents)).min(1).max(6).optional(), place: z.enum(labelPlaces).optional(), format: z.string().min(1).max(255).nullable().optional().describe('An Excel number format. null follows the cells'), separator: z.string().max(10).optional(), words: Words.optional(),
}).describe('What a label shows, where it stands and how it looks')
export const GridLook = z.union([z.enum(['none', 'quiet']), ChartColour])
const coloursIn = (value: unknown): readonly Colour[] => {
  const found = ChartColour.safeParse(value)
  if (found.success && typeof value === 'object' && value !== null && ('theme' in value || 'fixed' in value || 'lighter' in value || 'darker' in value)) return [found.data]
  return typeof value === 'object' && value !== null ? Object.values(value).flatMap(coloursIn) : []
}
export const wrongColour = (input: unknown): Refusal<'invalid'> | undefined =>
  coloursIn(input).every(isColour) ? undefined : refuse('invalid', 'A colour is either one of the theme, such as { "theme": "accent1" }, or a fixed one with six digits, such as { "fixed": "1F3864" }. "lighter" and "darker" are between 0 and 1')
