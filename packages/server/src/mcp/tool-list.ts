import { giving, byDefault, actions, isPreview, type ActionName } from '@office/core'
import type { Entered } from '../access/visitors.ts'
import { commonEdits, renaming } from '../actions/edit-listing.ts'
import { publishedAction } from '../contract/published.ts'
import type { Doors } from '../http/doors.ts'
import { addressOfView } from './file-view.ts'
import { paperwork } from '../actions/paperwork.ts'
import { previewWords } from './preview-words.ts'
import { toolWords } from './tools.data.ts'
import { Schema } from 'effect'

const ActionSchema = giving({
  type: Schema.Literal('object'),
  properties: byDefault(Schema.Record(Schema.String, Schema.Unknown), {}),
  required: byDefault(Schema.Array(Schema.String), []),
})
function withoutPaperwork(name: ActionName, schema: unknown): typeof ActionSchema.Type {
  const { additionalProperties: _, properties, required, ...rest } = Schema.decodeUnknownSync(ActionSchema)(schema),
    isAsked = (field: string): boolean => !paperwork.has(field) || (name === 'create' && field === 'changeId')
  return {
    ...rest,
    properties: Object.fromEntries(Object.entries(properties).filter(([field]) => isAsked(field))),
    required: required.filter(isAsked),
  }
}
const anyWholeNumber = Number.MAX_SAFE_INTEGER
const needs = { pdfJob: 'pdf', mergeJob: 'document' } as const
const isOffered = (key: string, doors: Doors): boolean =>
  key === 'pdfJob' || key === 'mergeJob' ? doors.types.has(needs[key]) : true
function withoutTheObvious(schema: unknown, doors: Doors): unknown {
  if (Array.isArray(schema)) return schema.map((one) => withoutTheObvious(one, doors))
  if (typeof schema !== 'object' || schema === null) return schema
  return Object.fromEntries(
    Object.entries(schema).flatMap(([key, value]: readonly [string, unknown]) =>
      key === '$schema' ||
      !isOffered(key, doors) ||
      (key === 'readOnly' && value === true) ||
      (key === 'maximum' && value === anyWholeNumber) ||
      (key === 'minimum' && value === -anyWholeNumber)
        ? []
        : [[key, withoutTheObvious(value, doors)]],
    ),
  )
}
export interface Tool {
  readonly name: ActionName
  readonly inputSchema: typeof ActionSchema.Type
  readonly [field: string]: unknown
}
export const toolNames = (who: Entered, doors: Doors): readonly ActionName[] =>
  Schema.Literals([
    'search',
    'fetch',
    'download',
    'open',
    'upload',
    'create',
    'edit',
    'undo',
    'restore',
    'merge',
    'share',
    'delete',
    'decide',
    'session',
  ]).literals.filter(
    (name) =>
      (name !== 'session' ||
        doors.types.has('deck') ||
        doors.types.has('pdf') ||
        doors.types.has('document') ||
        doors.types.has('spreadsheet')) &&
      (!who.only_reads || actions[name].kind === 'reads'),
  )

function editsInWords(doors: Doors): string {
  const each = [...doors.types].map(
    ([name, type]) =>
      `${name}${isPreview(name) ? ' (preview)' : ''}: ${commonEdits(type)
        .map((e) => `${e.does}: ${JSON.stringify(e.example)}`)
        .join('; ')}`,
  )
  return `\nCommon edits, by the kind of file.\n${each.join('\n')}\nEvery file: ${JSON.stringify(renaming.example)}. For all others, call fetch with what: "edits".`
}
export function toolList(doors: Doors, who: Entered): readonly Tool[] {
  const view = doors.inChat === undefined ? undefined : addressOfView(doors.inChat)
  return toolNames(who, doors).flatMap((name) => {
    const words = toolWords[name],
      action = actions[name],
      isRead = action.kind === 'reads'
    if (words === undefined) return []
    const fold = name === 'session' && doors.types.has('document')
    const navigate = name === 'session' && doors.types.has('pdf')
    const present = name === 'session' && doors.types.has('deck')
    const select = name === 'session' && doors.types.has('spreadsheet')
    const title =
      fold || navigate || select
        ? [
            ...(present ? ['Control a presentation', 'share a slide selection'] : []),
            ...(navigate ? [present ? 'navigate a PDF' : 'Navigate a PDF'] : []),
            ...(fold ? [navigate || present ? 'fold headings' : 'Fold headings'] : []),
            ...(select
              ? [fold || navigate || present ? 'share a spreadsheet selection' : 'Share a spreadsheet selection']
              : []),
          ].join(' or ')
        : words.title
    const help = [
      ...(name !== 'session' || present ? [words.says] : []),
      ...(select
        ? [
            'For spreadsheet.filterView inspect personal filters, then save a table or range and view, remove by name, undo or redo using session, sequence and revision. Read with fetch object, place and filterView.',
          ]
        : []),
      ...(select || fold || present
        ? [
            'To show where you work, join with a named selection and baseRevision. Observe the latest participants, then select or leave using the current session and sequence.',
          ]
        : []),
      ...(navigate
        ? [
            'For a PDF, inspect its outline, then start pdf.navigate with the revision, page and zoom. Supply the session and current sequence to change the view or close it.',
          ]
        : []),
      ...(fold
        ? [
            'For a document, fetch its outline, start document.collapse with its revision, then set expanded on a headingId using the current session and sequence. This affects only your private session.',
          ]
        : []),
    ].join(' ')
    const { does, input } = publishedAction(name, doors.types)
    return [
      {
        name,
        title,
        description: `${does}. ${help}${name === 'edit' ? editsInWords(doors) : ''}${name === 'create' ? previewWords(doors.types) : ''}`,
        inputSchema: withoutPaperwork(name, withoutTheObvious(input, doors)),
        annotations: {
          title,
          readOnlyHint: isRead,
          destructiveHint: words.destructive,
          idempotentHint: true,
          openWorldHint: false,
        },
        ...(name === 'open' && view !== undefined
          ? { _meta: { ui: { resourceUri: view, visibility: ['model', 'app'] }, 'ui/resourceUri': view } }
          : {}),
      },
    ]
  })
}
