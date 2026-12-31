// The product's own way to write a schema, and to turn one into JSON Schema. It runs with the Effect of this folder, so the product need not be installed.
import { registerHooks } from 'node:module'
const effect = import.meta.resolve('effect')
registerHooks({ resolve: (name, context, next) => name === 'effect' ? { url: effect, shortCircuit: true } : next(name, context) })
export const { Schema } = await import('effect')
export const { taking, giving, word, forms } = await import('../packages/core/src/define/action.ts')
export const { byDefault } = await import('../packages/core/src/define/by-default.ts')
export const { calendarDate, isMoment, isLocalTime } = await import('../packages/core/src/define/formats.ts')
export const { jsonSchema } = await import('../packages/core/src/define/json-schema.ts')
