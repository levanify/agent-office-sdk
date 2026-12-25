import { CannotStart, type Letter, type PlanOptions } from '@office/server'
import { z } from 'zod'

const most = z.number().int().min(1).nullable(),
  secondsForAnAnswer = 10
const Sender = z.strictObject({
  address: z.url({ protocol: /^https?$/ }),
  from: z.string().min(3),
  secret: z.string().min(1),
})
const TrialFile = z.strictObject({
  days: z.number().int().min(1).max(365),
  files: most,
  agentWork: most,
  requests: most,
  agentWorkOfAllTrials: z.number().int().min(1),
  letters: z.union([z.literal('print'), Sender]),
})
const example =
  '{ "days": 14, "files": 20, "agentWork": 200, "requests": 600, "agentWorkOfAllTrials": 20000, "letters": "print" }'

const sentBy =
  ({ address, from, secret }: z.infer<typeof Sender>) =>
  async ({ to, subject, text }: Letter): Promise<void> => {
    const { ok, status } = await fetch(address, {
      method: 'POST',
      redirect: 'error',
      signal: AbortSignal.timeout(secondsForAnAnswer * 1_000),
      headers: { 'content-type': 'application/json', authorization: `Bearer ${secret}` },
      body: JSON.stringify({ from, to, subject, text }),
    })
    if (!ok) throw new Error(`The service that sends letters answered with ${status}`)
  }
const printedBy =
  (tell: (line: string) => void) =>
  (letter: Letter): Promise<void> => {
    tell(`A letter to ${letter.to.join(', ')}\n${letter.subject}\n\n${letter.text}\n`)
    return Promise.resolve()
  }
export function trialIn(file: string, tell: (line: string) => void): PlanOptions {
  const read = TrialFile.safeParse(jsonIn(file))
  if (!read.success)
    throw new CannotStart(
      `The file that OFFICE_TRIAL_FILE names is not right. ${read.error.issues
        .slice(0, 3)
        .map((issue) => `${issue.path.length === 0 ? 'All of it' : issue.path.join('.')}: ${issue.message}`)
        .join('. ')}. It is like ${example}`,
    )
  const { letters, agentWorkOfAllTrials, ...trial } = read.data
  return {
    trial: { name: 'Trial', ...trial },
    agentWorkOfAllTrials,
    letters: letters === 'print' ? printedBy(tell) : sentBy(letters),
  }
}
function jsonIn(text: string): unknown {
  try {
    return z.unknown().parse(JSON.parse(text))
  } catch (error) {
    throw new CannotStart(`The file that OFFICE_TRIAL_FILE names is not JSON. It is like ${example}`, { cause: error })
  }
}
