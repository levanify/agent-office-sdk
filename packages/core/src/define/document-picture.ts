import { z } from 'zod'
import { giving, word } from './action.ts'
const edge = z.number()
export const documentPicture = giving({
  paragraph: z.string().min(1).max(400),
  width: z.number().positive().describe('Cropped picture width in points before rotation'),
  height: z.number().positive().describe('Cropped picture height in points before rotation'),
  rotation: z.number().min(0).lt(360),
  crop: giving({ left: edge, right: edge, top: edge, bottom: edge }),
  wrap: word(['inline', 'square', 'topBottom', 'front', 'behind', 'tight', 'through']),
})
