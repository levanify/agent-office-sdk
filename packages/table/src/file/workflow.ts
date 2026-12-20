import { tableId } from '../model/records.ts'
import { PersonId, record } from '@office/core'
import { bytesOfText, strictUtf8 } from '@office/ooxml'
import { z } from 'zod'
import { definition, invalid, parameters, reference } from '../model/workflow.ts'

export const receipt = record({ key: z.string().min(1), result: reference })
const run = record({ id: reference, input: parameters, receipts: z.array(receipt).max(1000).readonly() })
const state = record({ graph: definition, table: tableId, subject: PersonId, runs: z.array(run).max(256).readonly() })
export type Run = z.output<typeof run>
export type State = z.output<typeof state>
export function saveWorkflow(value: State) {
  return bytesOfText(JSON.stringify(value))
}
export function readWorkflow(bytes: Uint8Array) {
  const text = strictUtf8(bytes)
  if (text === undefined) return invalid()
  try {
    const parsed = state.safeParse(JSON.parse(text))
    return parsed.success ? parsed.data : invalid()
  } catch (error) {
    if (error instanceof SyntaxError) return invalid()
    throw error
  }
}
