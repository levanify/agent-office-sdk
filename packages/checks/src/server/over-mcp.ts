import { refuse } from '@office/core'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { agentOf, Caller, headersOf } from './test-office.ts'

const Told = z.object({
    result: z.object({ isError: z.boolean().optional(), structuredContent: z.record(z.string(), z.unknown()) }),
  }),
  Refused = z.object({ error: z.object({ refused: z.string(), message: z.string() }) })
export const askMcp = (origin: string, key: string, method: string, params: Readonly<Record<string, unknown>> = {}) =>
  new Browser(origin).post(
    '/mcp',
    { jsonrpc: '2.0', id: 1, method, params },
    { accept: 'application/json, text/event-stream', ...headersOf(key) },
  )
export const overMcp = (who: Caller, origin: string): Caller => {
  let agent: Promise<Caller> | undefined = 'authorization' in headersOf(who.key) ? Promise.resolve(who) : undefined
  return new Caller(who.office, who.key, async (_key, name, input) => {
    agent ??= agentOf(who)
    const { key } = await agent
    const {
      result: { isError, structuredContent },
    } = Told.parse((await askMcp(origin, key, 'tools/call', { name, arguments: input })).json)
    if (isError !== true) return structuredContent
    const { error } = Refused.parse(structuredContent)
    return refuse(error.refused, error.message)
  })
}
