import { z } from 'zod'

const readAs = <T>(form: z.ZodType<T>) => (given: unknown): T | undefined => form.safeParse(given).data
const word = z.unknown().transform(readAs(z.string())).optional(), some = z.unknown().transform(readAs(z.looseObject({}))).optional(), length = z.unknown().transform(readAs(z.number().positive())).optional(), inset = z.unknown().transform(readAs(z.number().nonnegative())).optional()
const Styles = z.looseObject({ variables: z.unknown().transform(readAs(z.record(z.string(), z.unknown()))).optional(), css: z.unknown().transform(readAs(z.looseObject({ fonts: word }))).optional() })
export const HostContext = z.looseObject({
  theme: z.unknown().transform(readAs(z.enum(['light', 'dark']))).optional(), styles: z.unknown().transform(readAs(Styles)).optional(), displayMode: word, availableDisplayModes: z.unknown().transform(readAs(z.array(z.string()))).optional(),
  containerDimensions: z.unknown().transform(readAs(z.looseObject({ width: length, maxWidth: length, height: length, maxHeight: length }))).optional(),
  safeAreaInsets: z.unknown().transform(readAs(z.looseObject({ top: inset, right: inset, bottom: inset, left: inset }))).optional(),
})
export type HostContext = z.infer<typeof HostContext>
const Capabilities = z.looseObject({ openLinks: some, serverTools: some, updateModelContext: some, message: some })
export const Greeting = z.looseObject({ hostCapabilities: z.unknown().transform(readAs(Capabilities)).optional(), hostContext: z.unknown().transform(readAs(HostContext)).optional() })
export type HostCapabilities = z.infer<typeof Capabilities>

export const Message = z.looseObject({ jsonrpc: z.literal('2.0'), id: z.union([z.string(), z.number()]).optional(), method: z.string().optional(), params: z.unknown(), result: z.unknown(), error: z.looseObject({ message: word }).optional() })
export const ToolInput = z.looseObject({ arguments: z.looseObject({ id: z.string(), place: z.string().optional(), draft: z.string().optional() }) })
export const ToolResult = z.looseObject({ isError: z.boolean().optional(), structuredContent: z.looseObject({}).optional(), content: z.unknown().transform(readAs(z.array(z.looseObject({ type: z.string(), text: word })))).optional() })
export type ToolResult = z.infer<typeof ToolResult>
export const wordsOf = ({ content = [] }: ToolResult): string => content.map(({ text }) => text ?? '').join(' ').trim()
export const Cancelled = z.looseObject({ reason: word })
