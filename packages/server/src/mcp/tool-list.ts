import { actions, type ActionName } from '@office/core'
import type { Entered } from '../access/sign-in.ts'
import { commonEdits, renaming } from '../actions/edit-listing.ts'
import { importsPages, publishedAction } from '../contract/published.ts'
import type { Doors } from '../http/doors.ts'
import { addressOfView } from './file-view.ts'
import { toolWords } from './tools.data.ts'
import { z } from 'zod'

const ActionSchema = z.looseObject({ type: z.literal('object') })
export interface Tool {
  readonly name: ActionName
  readonly inputSchema: z.infer<typeof ActionSchema>
  readonly [field: string]: unknown
}
export const toolNames = (who: Entered, doors: Doors): readonly ActionName[] =>
  Object.values(
    z.enum([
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
    ]).enum,
  ).filter(
    (name) =>
      (name !== 'session' ||
        doors.types.has('deck') ||
        doors.types.has('board') ||
        doors.types.has('pdf') ||
        doors.types.has('document') ||
        doors.types.has('spreadsheet')) &&
      (!who.only_reads || actions[name].kind === 'reads'),
  )

function editsInWords(doors: Doors): string {
  const each = [...doors.types].map(
    ([name, type]) =>
      `${name}: ${commonEdits(type)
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
    const board = name === 'session' && doors.types.has('board')
    const title =
      fold || navigate || select || board
        ? [
            ...(present ? ['Control a presentation or share a slide selection'] : []),
            ...(navigate ? [present ? 'navigate a PDF' : 'Navigate a PDF'] : []),
            ...(fold ? [navigate || present ? 'fold headings' : 'Fold headings'] : []),
            ...(select
              ? [fold || navigate || present ? 'share a spreadsheet selection' : 'Share a spreadsheet selection']
              : []),
            ...(board ? ['Prepare a private Board batch'] : []),
          ].join(' or ')
        : words.title
    const help = [
      ...(name !== 'session' || present ? [words.says] : []),
      ...(name === 'create' && importsPages(doors.types)
        ? [
            'Use board.importPages with type board, from for the first upload, and boardPages.pages to place PDF pages and PowerPoint slides as editable text or locked backdrops.',
          ]
        : []),
      ...(board
        ? [
            'Use board.brainstorm on a Board with step start, its revision and scope board. Set the private batch of addFrame edits. To reveal to all Board readers submit its exact edits with boardReveal, session, sequence, scope board and exactRevision true.',
            'Use board.breakout with step inspect for your rooms. Join with room, session, sequence and revision. Use edit with boardRoom to rename one assigned room frame. Leave to return to the main Board.',
          ]
        : []),
      ...(present
        ? [
            'To show where you work on a deck, use deck.coedit with step join, its revision and a slide or shape. Observe collaborators, then select or leave using the current session and sequence. It changes no file.',
          ]
        : []),
      ...(select
        ? [
            'For spreadsheet.filterView inspect personal filters, then save a table or range and view, remove by name, undo or redo using session, sequence and revision. Read with fetch object, place and filterView.',
            'Join with a named selection and baseRevision. Observe the latest participants, then select or leave using the current session and sequence.',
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
        description: `${does}. ${help}${name === 'edit' ? editsInWords(doors) : ''}${isRead ? '' : `\nBegin the changeId with "${who.generation}-".`}`,
        inputSchema: ActionSchema.parse(input),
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
