import { Result, Schema } from 'effect'
import { turnedInto, readAs, giving } from '@office/core'

const word = Schema.optional(
    turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(Schema.String, given))),
  ),
  some = Schema.optional(turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(giving({}), given)))),
  length = Schema.optional(
    turnedInto(Schema.Unknown, (given) =>
      Result.getOrUndefined(readAs(Schema.Finite.check(Schema.isGreaterThan(0)), given)),
    ),
  ),
  inset = Schema.optional(
    turnedInto(Schema.Unknown, (given) =>
      Result.getOrUndefined(readAs(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)), given)),
    ),
  )
const Styles = giving({
  variables: Schema.optional(
    turnedInto(Schema.Unknown, (given) =>
      Result.getOrUndefined(readAs(Schema.Record(Schema.String, Schema.Unknown), given)),
    ),
  ),
  css: Schema.optional(
    turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(giving({ fonts: word }), given))),
  ),
})
export const HostContext = giving({
  theme: Schema.optional(
    turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(Schema.Literals(['light', 'dark']), given))),
  ),
  styles: Schema.optional(turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(Styles, given)))),
  displayMode: word,
  availableDisplayModes: Schema.optional(
    turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(Schema.Array(Schema.String), given))),
  ),
  containerDimensions: Schema.optional(
    turnedInto(Schema.Unknown, (given) =>
      Result.getOrUndefined(
        readAs(giving({ width: length, maxWidth: length, height: length, maxHeight: length }), given),
      ),
    ),
  ),
  safeAreaInsets: Schema.optional(
    turnedInto(Schema.Unknown, (given) =>
      Result.getOrUndefined(readAs(giving({ top: inset, right: inset, bottom: inset, left: inset }), given)),
    ),
  ),
})
export type HostContext = typeof HostContext.Type
const Capabilities = giving({ openLinks: some, serverTools: some, updateModelContext: some, message: some })
export const Greeting = giving({
  hostCapabilities: Schema.optional(
    turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(Capabilities, given))),
  ),
  hostContext: Schema.optional(
    turnedInto(Schema.Unknown, (given) => Result.getOrUndefined(readAs(HostContext, given))),
  ),
})
export type HostCapabilities = typeof Capabilities.Type

export const Message = giving({
  jsonrpc: Schema.Literal('2.0'),
  id: Schema.optional(Schema.Union([Schema.String, Schema.Finite])),
  method: Schema.optional(Schema.String),
  params: Schema.optional(Schema.Unknown),
  result: Schema.optional(Schema.Unknown),
  error: Schema.optional(giving({ message: word })),
})
export const ToolInput = giving({
  arguments: giving({
    id: Schema.String,
    place: Schema.optional(Schema.String),
    draft: Schema.optional(Schema.String),
  }),
})
export const ToolResult = giving({
  isError: Schema.optional(Schema.Boolean),
  structuredContent: Schema.optional(giving({})),
  content: Schema.optional(
    turnedInto(Schema.Unknown, (given) =>
      Result.getOrUndefined(readAs(Schema.Array(giving({ type: Schema.String, text: word })), given)),
    ),
  ),
})
export type ToolResult = typeof ToolResult.Type
export const wordsOf = ({ content = [] }: ToolResult): string =>
  content
    .map(({ text }) => text ?? '')
    .join(' ')
    .trim()
export function saidIn(result: ToolResult): unknown {
  if (result.structuredContent !== undefined) return result.structuredContent
  const words = wordsOf(result)
  if (result.isError === true) {
    const [, refused, message] = /^([a-z_]+): (.*)$/s.exec(words) ?? []
    return refused === undefined ? undefined : { error: { refused, message } }
  }
  try {
    return Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(words))
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}
export const Cancelled = giving({ reason: word })
