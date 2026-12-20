import { record, refuse } from '@office/core'
import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { z } from 'zod'
import { fieldId } from '../model/contact.ts'
import { tableId } from '../model/records.ts'

export const componentName = z.string().regex(/^[a-zA-Z][a-zA-Z0-9_-]{0,63}$/)
const label = z.string().max(256).regex(/\S/).refine(s => s.isWellFormed())
export const width = z.int().min(1).max(12)
const item = Object.freeze({ id: componentName, span: width, table: tableId })
const columns = z.array(fieldId).min(1).max(64).readonly().refine(fields => new Set(fields).size === fields.length)
export const component = z.discriminatedUnion('kind', [
  record({ ...item, kind: z.literal('grid'), columns }),
  record({ ...item, kind: z.literal('metric'), dimension: fieldId, measure: fieldId }),
  record({ ...item, kind: z.literal('filter'), field: fieldId }),
  record({ ...item, kind: z.literal('button'), label, field: fieldId, actionRef: componentName }),
  record({ ...item, kind: z.literal('display'), field: fieldId, package: componentName, version: z.int().positive() }),
])
const page = record({ id: componentName, label, components: z.array(component).max(64).readonly() })
export const layout = record({ version: z.literal(1), pages: z.array(page).min(1).max(32).readonly() }).refine(app => {
  const components = app.pages.flatMap(p => p.components.map(c => c.id))
  return new Set(app.pages.map(p => p.id)).size === app.pages.length && new Set(components).size === components.length
})
export type AppLayout = z.input<typeof layout>
export type Layout = z.output<typeof layout>
export type Component = z.output<typeof component>
export const invalidLayout = () => refuse('invalid', 'Choose a version 1 record app with unique pages, components and valid placements')
export const saveApp = (app: Layout) => bytesOfText(JSON.stringify(app))

export function readApp(bytes: Uint8Array) {
  const text = strictUtf8(bytes)
  if (text === undefined) return invalidLayout()
  try {
    const parsed = layout.safeParse(JSON.parse(text))
    return parsed.success ? parsed.data : invalidLayout()
  } catch (error) {
    if (error instanceof SyntaxError) return invalidLayout()
    throw error
  }
}
