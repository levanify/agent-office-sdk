import { refuse } from '@office/core'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { Caller, headersOf, originOf } from './test-office.ts'

const Refused = z.object({ error: z.object({ refused: z.string(), message: z.string() }) }),
  Body = z.record(z.string(), z.unknown())
export const overHttp = (who: Caller, origin: string): { readonly caller: Caller; readonly status: () => number } => {
  const browser = new Browser(origin),
    last = { status: 0 }
  return {
    status: () => last.status,
    caller: new Caller(who.office, who.key, async (key, name, input) => {
      const page = await browser.post(`/v1/${name}`, input, { origin: originOf(who.office), ...headersOf(key) }),
        no = Refused.safeParse(page.json)
      last.status = page.status
      return no.success ? refuse(no.data.error.refused, no.data.error.message) : Body.parse(page.json)
    }),
  }
}
