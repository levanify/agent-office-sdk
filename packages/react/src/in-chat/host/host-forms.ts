import { z } from 'zod'

const word = z
    .unknown()
    .transform((given) => z.string().safeParse(given).data)
    .optional(),
  some = z
    .unknown()
    .transform((given) => z.looseObject({}).safeParse(given).data)
    .optional(),
  length = z
    .unknown()
    .transform((given) => z.number().positive().safeParse(given).data)
    .optional(),
  inset = z
    .unknown()
    .transform((given) => z.number().nonnegative().safeParse(given).data)
    .optional()
const Styles = z.looseObject({
  variables: z
    .unknown()
    .transform((given) => z.record(z.string(), z.unknown()).safeParse(given).data)
    .optional(),
  css: z
    .unknown()
    .transform((given) => z.looseObject({ fonts: word }).safeParse(given).data)
    .optional(),
})
export const HostContext = z.looseObject({
  theme: z
    .unknown()
    .transform((given) => z.enum(['light', 'dark']).safeParse(given).data)
    .optional(),
  styles: z
    .unknown()
    .transform((given) => Styles.safeParse(given).data)
    .optional(),
  displayMode: word,
  availableDisplayModes: z
    .unknown()
    .transform((given) => z.array(z.string()).safeParse(given).data)
    .optional(),
  containerDimensions: z
    .unknown()
    .transform(
      (given) =>
        z.looseObject({ width: length, maxWidth: length, height: length, maxHeight: length }).safeParse(given).data,
    )
    .optional(),
  safeAreaInsets: z
    .unknown()
    .transform((given) => z.looseObject({ top: inset, right: inset, bottom: inset, left: inset }).safeParse(given).data)
    .optional(),
})
export type HostContext = z.infer<typeof HostContext>
const Capabilities = z.looseObject({ openLinks: some, serverTools: some, updateModelContext: some, message: some })
export const Greeting = z.looseObject({
  hostCapabilities: z
    .unknown()
    .transform((given) => Capabilities.safeParse(given).data)
    .optional(),
  hostContext: z
    .unknown()
    .transform((given) => HostContext.safeParse(given).data)
    .optional(),
})
export type HostCapabilities = z.infer<typeof Capabilities>

export const Message = z.looseObject({
  jsonrpc: z.literal('2.0'),
  id: z.union([z.string(), z.number()]).optional(),
  method: z.string().optional(),
  params: z.unknown().optional(),
  result: z.unknown().optional(),
  error: z.looseObject({ message: word }).optional(),
})
export const ToolInput = z.looseObject({
  arguments: z.looseObject({ id: z.string(), place: z.string().optional(), draft: z.string().optional() }),
})
export const ToolResult = z.looseObject({
  isError: z.boolean().optional(),
  structuredContent: z.looseObject({}).optional(),
  content: z
    .unknown()
    .transform((given) => z.array(z.looseObject({ type: z.string(), text: word })).safeParse(given).data)
    .optional(),
})
export type ToolResult = z.infer<typeof ToolResult>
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
    return z.unknown().parse(JSON.parse(words))
  } catch (error) {
    if (error instanceof SyntaxError) return undefined
    throw error
  }
}
export const Cancelled = z.looseObject({ reason: word })
