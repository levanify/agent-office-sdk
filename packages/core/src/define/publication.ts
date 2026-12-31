import { Schema } from 'effect'
import { address } from './formats.ts'
import { giving, taking, word } from './action.ts'

const key = Schema.String.check(Schema.isPattern(/^[A-Za-z0-9_-]{1,40}$/))
const words = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(500), Schema.isPattern(/^[^\p{Cc}]+$/u))
const styles = ['author-year', 'key'] as const
export const publication = taking({
  key,
  author: words,
  title: words,
  year: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9999)),
  url: Schema.optional(address('https?').check(Schema.isMaxLength(2000))),
  style: Schema.Literals(styles),
})
const entry = Schema.Union([
  giving({ ...publication.fields, style: word(styles) }),
  giving({ key, legacy: Schema.Literal(true) }).check(
    Schema.makeFilter((shown) => ['author', 'title', 'year', 'url'].every((detail) => shown[detail] === undefined), {
      message: 'A legacy entry has no details',
    }),
  ),
])
export type Publication = Readonly<typeof publication.Type>
export type PublicationEntry = Readonly<typeof entry.Type>
export const publicationFields = {
  citations: Schema.optional(
    Schema.Array(key).annotate({ description: 'Publication keys cited by this paragraph, in reading order' }),
  ),
  publications: Schema.optional(
    Schema.Array(entry).annotate({
      description: 'Managed bibliography records in this paragraph. A legacy key needs full details before reuse.',
    }),
  ),
}
