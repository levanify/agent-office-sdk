import { readAs, refuse } from '@office/core'
import { Result, Schema } from 'effect'
import { Browser } from './browser.ts'
import { Caller, headersOf, originOf } from './test-office.ts'

const Refused = Schema.Struct({ error: Schema.Struct({ refused: Schema.String, message: Schema.String }) }),
  Body = Schema.Record(Schema.String, Schema.Unknown)
export const overHttp = (who: Caller, origin: string): { readonly caller: Caller; readonly status: () => number } => {
  const browser = new Browser(origin),
    last = { status: 0 }
  return {
    status: () => last.status,
    caller: new Caller(who.office, who.key, async (key, name, input) => {
      const page = await browser.post(`/v1/${name}`, input, { origin: originOf(who.office), ...headersOf(key) }),
        no = readAs(Refused, page.json)
      last.status = page.status
      return Result.isSuccess(no)
        ? refuse(no.success.error.refused, no.success.error.message)
        : Schema.decodeUnknownSync(Body)(page.json)
    }),
  }
}
