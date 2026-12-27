import { differences } from './differences.ts'
import { addInFormulas, macroModules, modelChecks } from './workbook-findings.ts'
import { traceSources } from './trace-sources.ts'
import { registeredFunction } from './registered-function.ts'
import { namedFunction } from './named-function.ts'
import { z } from 'zod'
import { presentation, presentationStates, showFields } from './presentation.ts'
import { forms, giving, word } from './action.ts'
import { viewOfPart } from './view-of-part.ts'
import {
  answer,
  cell,
  contentCell,
  inspectedObjects,
  contentEntries,
  decision,
  dependents,
  id,
  lately,
  next,
  staleNumbers,
  type,
  version,
} from './fields.ts'

export const parts = [
  'outline',
  'content',
  'object',
  'picture',
  'view',
  'comments',
  'history',
  'comparison',
  'trace',
  'checks',
  'macros',
  'addIns',
  'dependents',
  'edits',
  'capabilities',
  'presentation',
  'items',
  'draft',
  'approval',
] as const

export const fetchReply = giving({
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
  checks: modelChecks,
  macros: macroModules,
  addIns: addInFormulas,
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
          .describe('What it takes, written like a TypeScript type. A name with a capital letter is said in "shared"'),
        example: z.unknown().optional(),
      }),
    )
    .optional(),
  shared: z.record(z.string(), z.string()).optional().describe('What the names in "takes" stand for'),
  notThere: z.string().optional().describe('Which edits you named that there are none of, and which there are'),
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
        choices: z.array(z.string()).optional().describe('What decide takes for this item. Without it: main or draft'),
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
    .describe('The version of the file itself, beside which the draft was looked at. Send it as baseRevision to merge'),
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
      object: ['objects', 'notCurrent?', 'notCheckable?', 'notes?'],
      content: ['cells|text', 'range?', 'notCurrent?', 'notCheckable?', 'notes?'],
      picture: ['picture|pictures', 'notExact?', 'notCurrent?', 'notCheckable?', 'notes?'],
      view: ['mayEdit', 'view?', 'notCurrent?', 'notCheckable?', 'notes?'],
      comments: ['comments'],
      history: ['changes'],
      comparison: ['differences', 'differenceCount?', 'comparedRevision?', 'notCompared?'],
      checks: ['checks', 'notCurrent?', 'notCheckable?', 'notes?'],
      macros: ['macros', 'notCurrent?', 'notCheckable?', 'notes?'],
      addIns: ['addIns', 'notCurrent?', 'notCheckable?', 'notes?'],
      trace: ['sources', 'complete?', 'stopped?'],
      dependents: ['dependents?'],
      edits: ['edits', 'shared?', 'notThere?', 'capabilities?'],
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
)
