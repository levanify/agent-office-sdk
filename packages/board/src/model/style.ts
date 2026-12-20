import { lastingNumber, lastingText, record } from '@office/core'
import { z } from 'zod'

const colour = lastingText('Colour', 7, /^#[0-9a-fA-F]{6}$/)
const size = lastingNumber('FontSize').refine(n => n > 0 && n <= 1000)
export const preset = z.enum(['rect', 'diamond', 'note'])
export const style = record({ preset, fill: colour, colour, size, bold: z.boolean(), italic: z.boolean() })
