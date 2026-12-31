import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
const edge = Schema.Finite
export const documentPicture = giving({
  paragraph: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(400)),
  width: Schema.Finite.check(Schema.isGreaterThan(0)).annotate({
    description: 'Cropped picture width in points before rotation',
  }),
  height: Schema.Finite.check(Schema.isGreaterThan(0)).annotate({
    description: 'Cropped picture height in points before rotation',
  }),
  rotation: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(360)),
  crop: giving({ left: edge, right: edge, top: edge, bottom: edge }),
  wrap: word(['inline', 'square', 'topBottom', 'front', 'behind', 'tight', 'through']),
})
