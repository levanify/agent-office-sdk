import { z } from 'zod'
const edge = z.number()
export const documentPicture = z.strictObject({
  paragraph: z.string().min(1).max(400),
  width: z.number().positive().describe('Cropped picture width in points before rotation'),
  height: z.number().positive().describe('Cropped picture height in points before rotation'),
  rotation: z.number().min(0).lt(360),
  crop: z.strictObject({ left: edge, right: edge, top: edge, bottom: edge }),
  wrap: z.enum(['inline', 'square', 'topBottom', 'front', 'behind', 'tight', 'through']),
})
