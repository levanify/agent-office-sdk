import { actions, type ActionName } from '@office/core'
import type { Entered } from '../access/sign-in.ts'
import { commonEdits } from '../actions/edit-listing.ts'
import type { Doors } from '../http/doors.ts'
import { addressOfView } from './file-view.ts'
import { toolWords } from './tools.data.ts'
import { z } from 'zod'

const ActionSchema = z.looseObject({ type: z.literal('object') })
export interface Tool { readonly name: ActionName; readonly inputSchema: z.infer<typeof ActionSchema>; readonly [field: string]: unknown }
export const toolNames = (who: Entered): readonly ActionName[] => Object.values(z.enum(['search', 'fetch', 'download', 'open', 'upload', 'create', 'edit', 'undo', 'restore', 'merge', 'share', 'delete', 'decide']).enum).filter((name) => !who.only_reads || actions[name].kind === 'reads')

function editsInWords(doors: Doors): string {
  const each = [...doors.types].map(([name, type]) => `${name}: ${commonEdits(type).map((e) => `${e.does}: ${JSON.stringify({ edit: e.name, ...(typeof e.example === 'object' ? e.example : {}) })}`).join('; ')}`)
  return `\nCommon edits, by the kind of file.\n${each.join('\n')}\nEvery file: ${JSON.stringify({ edit: 'rename', title: 'Budget 2027' })}. For all others, call fetch with what: "edits".`
}
export function toolList(doors: Doors, who: Entered): readonly Tool[] {
  const view = doors.inChat === undefined ? undefined : addressOfView(doors.inChat)
  return toolNames(who).flatMap((name) => {
    const words = toolWords[name], action = actions[name], isRead = action.kind === 'reads'
    if (words === undefined) return []
    return [{
      name, title: words.title, description: `${action.does}. ${words.says}${name === 'edit' ? editsInWords(doors) : ''}${isRead ? '' : `\nBegin the changeId with "${who.generation}-".`}`,
      inputSchema: ActionSchema.parse(doors.contract.inputOf(name)),
      annotations: { title: words.title, readOnlyHint: isRead, destructiveHint: words.destructive, idempotentHint: true, openWorldHint: false },
      ...(name === 'open' && view !== undefined ? { _meta: { ui: { resourceUri: view, visibility: ['model', 'app'] }, 'ui/resourceUri': view } } : {}),
    }]
  })
}
