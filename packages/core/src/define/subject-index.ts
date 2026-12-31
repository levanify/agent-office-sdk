import { Schema } from 'effect'
import { giving, word } from './action.ts'
const level = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(80), Schema.isPattern(/^[^"\\:\p{Cc}]+$/u))
export const subjectLevels: Schema.Codec<readonly string[], readonly string[]> = Schema.Array(level).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(3),
)
const languages = ['en', 'de', 'sv'] as const
export const sortLanguage = Schema.Literals(languages)
const name = Schema.String.check(Schema.isPattern(/^_Idx\w{1,32}$/))
export const subjectFields = {
  subjectMarks: Schema.optional(
    Schema.Array(giving({ levels: subjectLevels, name }))
      .check(Schema.isMinLength(1), Schema.isMaxLength(1000))
      .annotate({
        description: 'Marked subjects on this paragraph. Use the paragraph ID and levels to remove a mark.',
      }),
  ),
  subjectCollation: Schema.optional(
    word(languages).annotate({ description: 'Sort order on the subject index heading' }),
  ),
  subjectEntry: Schema.optional(
    giving({
      label: Schema.String,
      destinations: Schema.Array(name).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
    }).annotate({ description: 'Subject path and the ordered names of the linked marks' }),
  ),
}
