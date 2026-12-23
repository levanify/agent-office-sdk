import { boardAt } from '../define/board-at.ts'
import { differences } from '../define/differences.ts'
import { traceSources } from '../define/trace-sources.ts'
import { cellFind, filterView, duplicateKeys, splitFields } from '../define/sheet-requests.ts'
import { registeredFunction } from '../define/registered-function.ts'
import { namedFunction } from '../define/named-function.ts'
import { z } from 'zod'
import { recordObjectFields, recordProjections } from '../define/record-projections.ts'
import { recordReads } from '../define/record-grid.ts'
import { presentation, presentationStates, showFields } from '../define/presentation.ts'
import { forms, giving, reads, taking, word } from '../define/action.ts'
import { viewOfPart } from '../define/view-of-part.ts'
import {
  answer,
  basis,
  cell,
  contentCell,
  inspectedObjects,
  contentEntries,
  decision,
  dependents,
  id,
  lately,
  next,
  page,
  staleNumbers,
  type,
  version,
} from '../define/fields.ts'

const parts = [
  'outline',
  'content',
  'object',
  'picture',
  'view',
  'comments',
  'history',
  'comparison',
  'trace',
  'dependents',
  'edits',
  'capabilities',
  'presentation',
  'items',
  'draft',
  'approval',
] as const

export const fetch = reads({
  role: 'viewer',
  does: 'Read a file, part of one, or a folder',
  order: 'as it stands in the file',
  roles: {
    olderVersion: 'editor',
    outline: 'viewer',
    content: 'viewer',
    object: 'viewer',
    picture: 'viewer',
    view: 'viewer',
    comments: 'commenter',
    history: 'editor',
    comparison: 'editor',
    trace: 'viewer',
    dependents: 'viewer',
    edits: 'viewer',
    capabilities: 'viewer',
    presentation: 'editor',
    items: 'viewer',
    draft: 'editor',
    approval: 'viewer',
  },
  input: taking({
    id: id.describe(
      'An ID we gave you, or the address of a file, review or approval. For capabilities before creation use spreadsheet, document or deck',
    ),
    what: z
      .enum(parts)
      .default('outline')
      .describe(
        'object reads cells or text with IDs. capabilities lists registered operations and permissions. Supply one operation ID in place for its input schema. dependents lists the files whose linked numbers are not what this file says now. view is for our own display inside a chat. Read content or picture instead',
      ),
    place: z
      .string()
      .max(2_000)
      .optional()
      .describe(
        'Such as Revenue!A1:F20, or an ID from the outline. For a deck object use Slide sections, Slide numbers, Slide designs, Background of Slide 1, Theme of Slide 1, Text fit of Slide 1/Title 1 or Text format of Slide 1/Title 1. Substitute addresses from the outline. For edits, the names of the edits you want in full. For spreadsheet history, name one cell at revision to follow its values and authors after since through sorts and moves. Keep following next even on empty pages',
      ),
    places: z
      .array(z.string().max(2_000))
      .min(1)
      .max(8)
      .optional()
      .describe('For picture: several slides, pages or ranges at once, instead of "place"'),
    ...recordReads,
    boardAt: boardAt
      .optional()
      .describe(
        'Board id, bound frame ID and current Board revision. Supply the Records ID, table ID as place and a matching object grid. Repeat for each page.',
      ),
    filterView: filterView
      .optional()
      .describe(
        'Private spreadsheet object read. Select a table or range with headings. Returns only matching visible row IDs and addresses. Does not change other readers or the workbook.',
      ),
    duplicates: duplicateKeys
      .optional()
      .describe(
        'Preview deleteRows on a spreadsheet object range. Keys are column letters. Each duplicate row has its ID and address, and text gives the retained row. Defaults to a header, case-insensitive text and keeping the first row.',
      ),
    split: splitFields
      .optional()
      .describe(
        'Spreadsheet object read on a single column. Preview splitText without changing cells. Each field has its proposed text, destination and current cell. A collision needs overwrite permission.',
      ),
    find: cellFind
      .optional()
      .describe(
        'For spreadsheet object reads. Match a value, formatted text or formula in the specified range. By default match part of a cell and ignore case.',
      ),
    only: z
      .enum(['linked', 'cited', 'no_source'])
      .optional()
      .describe(
        'For trace. no_source lists only the numbers that nobody can check. Look at them before a file goes out',
      ),
    draft: id.optional(),
    revision: version.optional(),
    since: version.optional().describe('Everything after this revision'),
    comparedWith: id
      .optional()
      .describe('For comparison, another document to set beside this one. It needs the editor role on both'),
    categories: z
      .array(z.enum(['words', 'formatting', 'layout']))
      .min(1)
      .max(3)
      .optional()
      .describe('With comparedWith, only these kinds of difference'),
    ...page,
    ...basis,
  }),
  reply: giving({
    id,
    type,
    what: word(parts),
    title: z.string().optional(),
    revision: z.int(),
    next,
    outline: z
      .array(
        giving({
          place: z.string(),
          title: z.string(),
          id: z.string().optional(),
          depth: z.int().min(1).max(9).optional(),
          namedFunction,
          registeredFunction,
          parent: id.optional(),
        }),
      )
      .optional(),
    cells: z.array(z.array(contentCell)).optional(),
    objects: inspectedObjects,
    ...recordProjections,
    range: z.string().optional(),
    text: contentEntries,
    picture: z.string().optional().describe('A PNG as base64'),
    notExact: z.array(z.string()).optional().describe('What the picture could not show exactly'),
    pictures: z
      .array(
        giving({
          place: z.string(),
          picture: z.string(),
          notExact: z.array(z.string()).optional(),
          next: z
            .string()
            .optional()
            .describe('There are more pages of this place. Ask for it alone, with this in "after"'),
        }),
      )
      .optional()
      .describe('One for each of "places"'),
    view: viewOfPart
      .optional()
      .describe(
        'Left out when the file has not changed since the revision in "since" and you name the place. notCurrent then still says which linked numbers on it are not current now. When that list is another one than before, ask again without since',
      ),
    mayEdit: z.boolean().optional().describe('For a view: whether this person may change the file here'),
    items: z.array(giving({ id, type, title: z.string(), ...lately })).optional(),
    comments: z
      .array(
        giving({
          id,
          place: z.string(),
          by: z.string(),
          text: z.string(),
          open: z.boolean(),
          at: z.string().optional(),
          replyTo: z.string().optional(),
        }),
      )
      .optional(),
    changes: z
      .array(
        giving({
          id,
          revision: z.int(),
          cellChange: giving({ place: z.string(), before: cell.optional(), after: cell })
            .optional()
            .describe('Historical cell address, previous and resulting values for this change'),
          by: z.string(),
          at: z.string(),
          says: z.string().optional(),
          via: z.string().optional(),
          request: z.string().optional(),
          decisions: z.array(decision).optional().describe('For a merge: who chose what where two changes clashed'),
          edited: z.boolean().optional().describe('false: no edits, so nothing to take back'),
        }),
      )
      .optional(),
    dependents,
    differenceCount: z.int().optional().describe('Count for the full revision pair'),
    comparedRevision: z.int().optional().describe('The version of the second document'),
    differences,
    complete: z
      .boolean()
      .optional()
      .describe('Only a complete trace can rule out missing sources. Follow next even when sources is empty'),
    stopped: word(['page_limit', 'work_limit']).optional().describe('Why this trace needs another page'),
    sources: traceSources,
    notCurrent: z.optional(staleNumbers.notCurrent),
    notCheckable: staleNumbers.notCheckable,
    notes: z.array(z.string()).optional(),
    notCompared: z.array(z.string()).optional().describe('What a comparison left out, and in which document'),
    capabilities: giving({
      office: z.boolean(),
      pages: z.boolean(),
      view: z.boolean(),
      links: z.boolean(),
      citations: z.boolean(),
      values: z.boolean(),
      endings: z.array(z.string()),
    })
      .optional()
      .describe(
        'Providers registered for this file type and file extensions it accepts. Access still depends on your role',
      ),
    presentation: giving({ ...presentation })
      .meta(forms('status', presentationStates, showFields))
      .optional()
      .describe(
        'The presentation you explicitly shared with your agents. Pass its session in place to require the same show.',
      ),
    operations: z
      .array(
        giving({
          id: z.string(),
          name: z.string(),
          version: z.int(),
          action: word(['edit']),
          does: z.string(),
          role: word(['commenter', 'editor']),
          permission: word(['allowed', 'denied', 'requires_file']),
          refuses: z.array(z.string()),
          schema: z.unknown().optional(),
          example: z.unknown().optional(),
        }),
      )
      .optional(),
    edits: z
      .array(
        giving({
          name: z.string(),
          does: z.string(),
          takes: z
            .string()
            .optional()
            .describe(
              'What it takes, written like a TypeScript type. A name with a capital letter is said in "shared"',
            ),
          example: z.unknown().optional(),
        }),
      )
      .optional(),
    shared: z.record(z.string(), z.string()).optional().describe('What the names in "takes" stand for'),
    clashes: z
      .array(
        giving({
          item: id,
          place: z.string(),
          why: z.string(),
          holds: z
            .int()
            .optional()
            .describe(
              'This question stands for so many results. Read all of them before the choice: send its item as "place"',
            ),
          before: cell.optional().describe('What it was when the draft began'),
          main: cell.optional(),
          draft: cell.optional(),
          merged: cell.optional().describe('What it comes to after the merge, when both sides moved it'),
          changedBy: z.string().optional().describe('Who changed it in the file since'),
          changedAt: z.string().optional(),
          suggests: z
            .string()
            .optional()
            .describe('What an agent suggests to choose, or cannot_tell. Then a person decides'),
          suggestsWhy: z.string().optional(),
          suggestedBy: z.string().optional(),
          choices: z
            .array(z.string())
            .optional()
            .describe('What decide takes for this item. Without it: main or draft'),
          choice: z.string().optional().describe('What was decided. Without it, this is open'),
          decidedBy: z.string().optional(),
          decidedVia: word(['web', 'agent']).optional(),
          decidedWhy: z.string().optional().describe('The reason of the agent that decided'),
          handedOverBy: z.string().optional().describe('Who let the agent decide'),
        }),
      )
      .optional(),
    draft: id.optional(),
    draftState: word(['private', 'review', 'merged', 'closed']).optional(),
    fileRevision: version
      .optional()
      .describe(
        'The version of the file itself, beside which the draft was looked at. Send it as baseRevision to merge',
      ),
    youMay: word(['decide', 'suggest'])
      .optional()
      .describe('What decide does here when you call it: decide, or only suggest'),
    handedOver: giving({ by: z.string(), at: z.string() })
      .optional()
      .describe('Who lets agents decide this review, and since when'),
    review: id.optional().describe('Pass to merge to require the inspected revisions of all accessible draft files'),
    alsoIn: z
      .array(
        giving({
          id,
          title: z.string(),
          open: z.int(),
          revision: version.optional(),
          fileRevision: version.optional(),
        }),
      )
      .optional()
      .describe('Other accessible files in this draft including those without conflicts'),
    approval: word(['waiting', 'approved', 'declined', 'expired', 'withdrawn']).optional(),
    approvalUrl: z.string().optional(),
    ...answer,
  }).meta(
    forms(
      'what',
      {
        outline: ['outline', 'notCurrent?', 'notCheckable?', 'notes?'],
        object: recordObjectFields,
        content: ['cells|text', 'range?', 'notCurrent?', 'notCheckable?', 'notes?'],
        picture: ['picture|pictures', 'notExact?', 'notCurrent?', 'notCheckable?', 'notes?'],
        view: ['mayEdit', 'view?', 'notCurrent?', 'notCheckable?', 'notes?'],
        comments: ['comments'],
        history: ['changes'],
        comparison: ['differences', 'differenceCount?', 'comparedRevision?', 'notCompared?'],
        trace: ['sources', 'complete?', 'stopped?'],
        dependents: ['dependents?'],
        edits: ['edits', 'shared?', 'capabilities?'],
        capabilities: ['capabilities', 'operations'],
        presentation: ['presentation'],
        items: ['items'],
        draft: [
          'clashes',
          'draft?',
          'draftState?',
          'fileRevision?',
          'youMay?',
          'handedOver?',
          'alsoIn?',
          'review?',
          'notes?',
        ],
        approval: ['approval', 'approvalUrl?'],
      },
      ['title?', 'next?'],
    ),
  ),
})
