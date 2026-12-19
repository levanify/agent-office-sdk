import { z } from 'zod'

const some = z.looseObject({}).optional().catch(undefined), length = z.number().positive().finite().optional().catch(undefined), inset = z.number().nonnegative().finite().catch(0)
export const HostContext = z.looseObject({
  theme: z.enum(['light', 'dark']).optional().catch(undefined),
  styles: z.looseObject({ variables: z.record(z.string(), z.unknown()).optional().catch(undefined), css: z.looseObject({ fonts: z.string().optional().catch(undefined) }).optional().catch(undefined) }).optional().catch(undefined),
  displayMode: z.string().optional().catch(undefined), availableDisplayModes: z.array(z.string()).optional().catch(undefined),
  containerDimensions: z.looseObject({ width: length, maxWidth: length, height: length, maxHeight: length }).optional().catch(undefined),
  safeAreaInsets: z.looseObject({ top: inset, right: inset, bottom: inset, left: inset }).optional().catch(undefined),
})
export type HostContext = z.infer<typeof HostContext>
const Capabilities = z.looseObject({ openLinks: some, serverTools: some, updateModelContext: some, message: some })
export const Greeting = z.looseObject({ hostCapabilities: Capabilities.catch({}), hostContext: HostContext.catch({}) })
export type HostCapabilities = z.infer<typeof Capabilities>

export const Message = z.looseObject({ jsonrpc: z.literal('2.0'), id: z.union([z.string(), z.number()]).optional(), method: z.string().optional(), params: z.unknown(), result: z.unknown(), error: z.looseObject({ message: z.string().catch('') }).optional().catch({ message: '' }) })
export const ToolInput = z.looseObject({ arguments: z.looseObject({ id: z.string(), place: z.string().optional(), draft: z.string().optional() }) })
export const ToolResult = z.looseObject({ isError: z.boolean().optional(), structuredContent: z.looseObject({}).optional(), content: z.array(z.looseObject({ type: z.string(), text: z.string().optional() })).catch([]) })
export type ToolResult = z.infer<typeof ToolResult>
export const Cancelled = z.looseObject({ reason: z.string().optional().catch(undefined) })
