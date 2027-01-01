import { CannotStart, type Letter, type PlanOptions } from '@office/server/effect'
import { Effect, Result, Schema } from 'effect'
import { taking, address, issuesIn, readAs } from '@office/core'
import { requested } from './outside.ts'
import { promised } from './run.ts'

const most = Schema.NullOr(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1))),
  secondsForAnAnswer = 10
const Sender = taking({
  address: address('https?'),
  from: Schema.String.check(Schema.isMinLength(3)),
  secret: Schema.String.check(Schema.isMinLength(1)),
})
const TrialFile = taking({
  days: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(365)),
  files: most,
  agentWork: most,
  requests: most,
  agentWorkOfAllTrials: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)),
  letters: Schema.Union([Schema.Literal('print'), Sender]),
})
const example =
  '{ "days": 14, "files": 20, "agentWork": 200, "requests": 600, "agentWorkOfAllTrials": 20000, "letters": "print" }'

class LetterRefused extends Schema.TaggedError<LetterRefused, { readonly brand: unique symbol }>()('LetterRefused', {
  message: Schema.String,
  status: Schema.Finite,
}) {}
const sentBy =
  ({ address, from, secret }: typeof Sender.Type) =>
  ({ to, subject, text }: Letter): Promise<void> =>
    promised(
      requested(address, {
        method: 'POST',
        redirect: 'error',
        signal: AbortSignal.timeout(secondsForAnAnswer * 1_000),
        headers: { 'content-type': 'application/json', authorization: `Bearer ${secret}` },
        body: JSON.stringify({ from, to, subject, text }),
      }).pipe(
        Effect.flatMap(({ ok, status }) =>
          ok
            ? Effect.void
            : new LetterRefused({ message: `The service that sends letters answered with ${status}`, status }),
        ),
      ),
    )
const printedBy =
  (tell: (line: string) => void) =>
  (letter: Letter): Promise<void> => {
    tell(`A letter to ${letter.to.join(', ')}\n${letter.subject}\n\n${letter.text}\n`)
    return Promise.resolve()
  }
const readJson = Schema.decodeUnknownEffect(Schema.fromJsonString(Schema.Unknown))
const jsonIn = (text: string): Effect.Effect<unknown, CannotStart> =>
  Effect.mapError(
    readJson(text),
    (cause) =>
      new CannotStart({ message: `The file that OFFICE_TRIAL_FILE names is not JSON. It is like ${example}`, cause }),
  )
export const trialIn = Effect.fn('trialIn')(function* (
  file: string,
  tell: (line: string) => void,
): Effect.fn.Return<PlanOptions, CannotStart> {
  const read = readAs(TrialFile, yield* jsonIn(file))
  if (Result.isFailure(read)) {
    const issues = issuesIn(read.failure)
      .slice(0, 3)
      .map((issue) => `${issue.path.length === 0 ? 'All of it' : issue.path.join('.')}: ${issue.message}`)
    return yield* new CannotStart({
      message: `The file that OFFICE_TRIAL_FILE names is not right. ${issues.join('. ')}. It is like ${example}`,
    })
  }
  const { letters, agentWorkOfAllTrials, ...trial } = read.success
  return {
    trial: { name: 'Trial', ...trial },
    agentWorkOfAllTrials,
    letters: letters === 'print' ? printedBy(tell) : sentBy(letters),
  }
})
