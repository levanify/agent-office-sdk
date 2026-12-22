import { z } from 'zod'
import { giving, taking } from './action.ts'

const section = {
  label: z.string().max(256).regex(/\S/),
  fields: z.array(z.string().min(1).max(200)).min(1).max(256).readonly(),
}
export const recordDetail = taking({
  version: z.literal(1),
  sections: z.array(taking(section)).min(1).max(64).readonly(),
}).refine(({ sections }) => {
  const labels = new Set(sections.map(({ label }) => label.trim()))
  const selected = sections.flatMap(({ fields }) => fields)
  return (
    labels.size === sections.length &&
    sections.every(({ label }) => label.isWellFormed()) &&
    new Set(selected).size === selected.length
  )
})
export type RecordDetail = Readonly<z.infer<typeof recordDetail>>
export const shownDetail = giving({
  version: z.literal(1),
  sections: z.array(giving(section)).min(1).max(64).readonly(),
})
