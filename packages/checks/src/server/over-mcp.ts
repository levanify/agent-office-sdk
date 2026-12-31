import { byDefault, giving, readAs, refuse } from '@office/core'
import { Result, Schema } from 'effect'
import { Browser } from './browser.ts'
import { agentOf, Caller, headersOf } from './test-office.ts'

const Told = Schema.Struct({
    result: Schema.Struct({
      isError: Schema.optional(Schema.Boolean),
      structuredContent: Schema.Record(Schema.String, Schema.Unknown),
      content: byDefault(Schema.Array(giving({ type: Schema.String, data: Schema.optional(Schema.String) })), []),
    }),
  }),
  Refused = Schema.Struct({ error: Schema.Struct({ refused: Schema.String, message: Schema.String }) })
const Several = Schema.Array(giving({})),
  Cells = Schema.Array(Schema.Array(Schema.Record(Schema.String, Schema.Unknown)))
function widthOf(range: string): number {
  const [from = '', to = from] = range
      .slice(range.lastIndexOf('!') + 1)
      .replaceAll(/[$\d]/g, '')
      .split(':'),
    number = (letters: string) => Array.from(letters).reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0)
  return number(to) - number(from) + 1
}
export function wholeReply(
  { cells, range, pictures, ...rest }: Readonly<Record<string, unknown>>,
  content: readonly { readonly data?: string | undefined }[],
): Readonly<Record<string, unknown>> {
  const several = Result.getOrUndefined(readAs(Several, pictures)),
    drawn = content.flatMap(({ data }) => (data === undefined ? [] : [data])),
    width = typeof range === 'string' ? widthOf(range) : 0
  const whole = Result.getOrUndefined(readAs(Cells, cells))?.map((row) =>
    Array.from({ length: Math.max(width, row.length) }, (_, i) => {
      const { state, ...cell } = row[i] ?? {}
      return {
        state:
          state ?? (Object.keys(cell).length === 0 ? 'empty' : cell['formula'] === undefined ? 'typed' : 'calculated'),
        ...cell,
      }
    }),
  )
  return {
    ...rest,
    ...(range === undefined ? {} : { range }),
    ...(whole === undefined ? {} : { cells: whole }),
    ...(several !== undefined
      ? { pictures: several.map((one, i) => ({ ...one, picture: drawn[i] })) }
      : drawn[0] === undefined
        ? {}
        : { picture: drawn[0] }),
  }
}
const obvious: readonly (readonly [string, unknown])[] = [
  ['readOnly', true],
  ['maximum', Number.MAX_SAFE_INTEGER],
  ['minimum', -Number.MAX_SAFE_INTEGER],
]
const Listed = giving({
  properties: Schema.Record(Schema.String, Schema.Unknown),
  required: Schema.Array(Schema.String),
})
export function asListed(input: unknown): Readonly<Record<string, unknown>> {
  const {
      additionalProperties: _,
      properties,
      required,
      ...rest
    } = Schema.decodeUnknownSync(Listed)(
      JSON.parse(
        JSON.stringify(input, (key, value: unknown) =>
          key === '$schema' || obvious.some(([name, said]) => key === name && value === said) ? undefined : value,
        ),
      ),
    ),
    { changeId: _changeId, request: _request, ...shown } = properties
  return {
    ...rest,
    properties: shown,
    required: required.filter((field) => field !== 'changeId' && field !== 'request'),
  }
}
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
      result: { isError, structuredContent, content },
    } = Schema.decodeUnknownSync(Told)((await askMcp(origin, key, 'tools/call', { name, arguments: input })).json)
    if (isError !== true) return wholeReply(structuredContent, content)
    const { error } = Schema.decodeUnknownSync(Refused)(structuredContent)
    return refuse(error.refused, error.message)
  })
}
