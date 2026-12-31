import { Schema } from 'effect'
import { forms, giving, personOnly, taking, word } from '../define/action.ts'
import { answer, basis, callId, id, outcome, taken } from '../define/fields.ts'

const decision = taking({
  item: id.annotate({
    description:
      'The item of the review, the same ID again for an approval or a whole review, or signature for a signed file',
  }),
  choice: Schema.String.check(Schema.isMaxLength(200)).annotate({
    description:
      'One of the choices shown. An agent may also say cannot_tell. For a whole review, a person sends agent to hand it over, or person to take it back. For the signature of a file, a person sends end, and then the file can be changed',
  }),
  why: Schema.optional(
    Schema.String.check(Schema.isMaxLength(1_000)).annotate({
      description: 'Why an agent chooses this. The person reads it. Needed when the agent decides',
    }),
  ),
})
export const decide = personOnly({
  role: 'viewer',
  does: 'Approve a request, or choose numbers in a review. An agent only suggests choices, until a person hands it that review',
  input: taking({
    id,
    decisions: Schema.Array(decision)
      .check(Schema.isMinLength(1), Schema.isMaxLength(500))
      .annotate({ description: 'Every item once. All of them count, or none' }),
    changeId: callId,
    ...basis,
  }),
  reply: giving({
    status: word(['done', 'waiting_for_approval', 'suggested']),
    ...taken,
    approvalUrl: Schema.optional(Schema.String),
    reviewUrl: Schema.optional(Schema.String),
    decided: Schema.optional(
      Schema.Int.annotate({ description: 'How many of these places are decided now. The others wait for a person' }),
    ),
    ...answer,
  }).annotate(forms('status', { ...outcome, suggested: ['reviewUrl', 'decided'] }, ['decided?'])),
})
