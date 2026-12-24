import { z } from 'zod'
import { labelContents, labelPlaces } from '../charts/chart-spec.ts'
import { ChartColour, dashNames } from '../charts/looks.ts'

export const ChartAt = z
  .string()
  .min(1)
  .max(2_000)
  .describe('Chart, e.g. Slide 3/Chart 2, Revenue!Chart 1 or document chart 1.')
export const SeriesRef = z
  .union([z.string().max(2_000), z.int().min(1).max(255)])
  .describe('Series name, or number from 1')
export const PointRef = z
  .union([z.string().max(2_000), z.int().min(1).max(1_048_576)])
  .describe('Point label, e.g. "2024", or number from 1')
export const Words = z.strictObject({
  size: z.number().min(1).max(400).optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  colour: ChartColour.optional(),
  font: z.string().min(1).max(200).optional(),
})
export const LabelLook = z.strictObject({
  shows: z.array(z.enum(labelContents)).min(1).max(6).optional(),
  place: z.enum(labelPlaces).optional(),
  format: z.string().min(1).max(255).nullable().optional().describe('null follows the cells'),
  separator: z.string().max(10).optional(),
  words: Words.optional(),
})
export const LineLook = z.strictObject({
  colour: ChartColour.optional(),
  width: z.number().min(0).max(1_584).optional().describe('Line points'),
  dash: z.enum(dashNames).optional(),
})
export const GridLook = z.union([z.enum(['none', 'quiet']), ChartColour])
const size = z.number().min(20).max(5_000).optional()
export const ChartPlace = z
  .strictObject({
    x: z.number().min(-100_000).max(100_000).optional(),
    y: z.number().min(-100_000).max(100_000).optional(),
    width: size,
    height: size,
  })
  .describe('Points from the slide top left. Omitted is automatic. Sheets anchor at a cell.')
export const ChartSize = z.strictObject({
  width: size.describe('In points. Left out, as wide as the text, up to 6.5 inches'),
  height: size,
})
