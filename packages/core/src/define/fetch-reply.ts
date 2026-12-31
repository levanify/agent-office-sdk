import { differences } from './differences.ts'
import { addInFormulas, macroModules, modelChecks } from './workbook-findings.ts'
import { traceSources } from './trace-sources.ts'
import { registeredFunction } from './registered-function.ts'
import { namedFunction } from './named-function.ts'
import { Schema } from 'effect'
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
  title: Schema.optional(Schema.String),
  revision: Schema.Int,
  next,
  outline: Schema.optional(
    Schema.Array(
      giving({
        place: Schema.String,
        title: Schema.String,
        id: Schema.optional(Schema.String),
        depth: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9))),
        namedFunction,
        registeredFunction,
        parent: Schema.optional(id),
      }),
    ),
  ),
  cells: Schema.optional(Schema.Array(Schema.Array(contentCell))),
  objects: inspectedObjects,
  range: Schema.optional(Schema.String),
  text: contentEntries,
  picture: Schema.optional(Schema.String.annotate({ description: 'A PNG as base64' })),
  notExact: Schema.optional(
    Schema.Array(Schema.String).annotate({ description: 'What the picture could not show exactly' }),
  ),
  pictures: Schema.optional(
    Schema.Array(
      giving({
        place: Schema.String,
        picture: Schema.String,
        notExact: Schema.optional(Schema.Array(Schema.String)),
        next: Schema.optional(
          Schema.String.annotate({
            description: 'There are more pages of this place. Ask for it alone, with this in "after"',
          }),
        ),
      }),
    ).annotate({ description: 'One for each of "places"' }),
  ),
  view: Schema.optional(
    viewOfPart.annotate({
      description:
        'Left out when the file has not changed since the revision in "since" and you name the place. notCurrent then still says which linked numbers on it are not current now. When that list is another one than before, ask again without since',
    }),
  ),
  mayEdit: Schema.optional(
    Schema.Boolean.annotate({ description: 'For a view: whether this person may change the file here' }),
  ),
  items: Schema.optional(Schema.Array(giving({ id, type, title: Schema.String, ...lately }))),
  comments: Schema.optional(
    Schema.Array(
      giving({
        id,
        place: Schema.String,
        by: Schema.String,
        text: Schema.String,
        open: Schema.Boolean,
        at: Schema.optional(Schema.String),
        replyTo: Schema.optional(Schema.String),
      }),
    ),
  ),
  changes: Schema.optional(
    Schema.Array(
      giving({
        id,
        revision: Schema.Int,
        cellChange: Schema.optional(
          giving({ place: Schema.String, before: Schema.optional(cell), after: cell }).annotate({
            description: 'Historical cell address, previous and resulting values for this change',
          }),
        ),
        by: Schema.String,
        at: Schema.String,
        says: Schema.optional(Schema.String),
        via: Schema.optional(Schema.String),
        request: Schema.optional(Schema.String),
        decisions: Schema.optional(
          Schema.Array(decision).annotate({ description: 'For a merge: who chose what where two changes clashed' }),
        ),
        edited: Schema.optional(Schema.Boolean.annotate({ description: 'false: no edits, so nothing to take back' })),
      }),
    ),
  ),
  dependents,
  differenceCount: Schema.optional(Schema.Int.annotate({ description: 'Count for the full revision pair' })),
  comparedRevision: Schema.optional(Schema.Int.annotate({ description: 'The version of the second document' })),
  differences,
  complete: Schema.optional(
    Schema.Boolean.annotate({
      description: 'Only a complete trace can rule out missing sources. Follow next even when sources is empty',
    }),
  ),
  stopped: Schema.optional(
    word(['page_limit', 'work_limit']).annotate({ description: 'Why this trace needs another page' }),
  ),
  sources: traceSources,
  notCurrent: Schema.optional(staleNumbers.notCurrent),
  notCheckable: staleNumbers.notCheckable,
  checks: modelChecks,
  macros: macroModules,
  addIns: addInFormulas,
  notes: Schema.optional(Schema.Array(Schema.String)),
  notCompared: Schema.optional(
    Schema.Array(Schema.String).annotate({ description: 'What a comparison left out, and in which document' }),
  ),
  capabilities: Schema.optional(
    giving({
      office: Schema.Boolean,
      pages: Schema.Boolean,
      view: Schema.Boolean,
      links: Schema.Boolean,
      citations: Schema.Boolean,
      values: Schema.Boolean,
      endings: Schema.Array(Schema.String),
    }).annotate({
      description:
        'Providers registered for this file type and file extensions it accepts. Access still depends on your role',
    }),
  ),
  presentation: Schema.optional(
    giving({ ...presentation })
      .annotate(forms('status', presentationStates, showFields))
      .annotate({
        description:
          'The presentation you explicitly shared with your agents. Pass its session in place to require the same show.',
      }),
  ),
  operations: Schema.optional(
    Schema.Array(
      giving({
        id: Schema.String,
        name: Schema.String,
        version: Schema.Int,
        action: word(['edit']),
        does: Schema.String,
        role: word(['commenter', 'editor']),
        permission: word(['allowed', 'denied', 'requires_file']),
        refuses: Schema.Array(Schema.String),
        schema: Schema.optional(Schema.Unknown),
        example: Schema.optional(Schema.Unknown),
      }),
    ),
  ),
  edits: Schema.optional(
    Schema.Array(
      giving({
        name: Schema.String,
        does: Schema.String,
        takes: Schema.optional(
          Schema.String.annotate({
            description:
              'What it takes, written like a TypeScript type. A name with a capital letter is said in "shared"',
          }),
        ),
        example: Schema.optional(Schema.Unknown),
      }),
    ),
  ),
  shared: Schema.optional(
    Schema.Record(Schema.String, Schema.String).annotate({ description: 'What the names in "takes" stand for' }),
  ),
  notThere: Schema.optional(
    Schema.String.annotate({ description: 'Which edits you named that there are none of, and which there are' }),
  ),
  clashes: Schema.optional(
    Schema.Array(
      giving({
        item: id,
        place: Schema.String,
        why: Schema.String,
        holds: Schema.optional(
          Schema.Int.annotate({
            description:
              'This question stands for so many results. Read all of them before the choice: send its item as "place"',
          }),
        ),
        before: Schema.optional(cell.annotate({ description: 'What it was when the draft began' })),
        main: Schema.optional(cell),
        draft: Schema.optional(cell),
        merged: Schema.optional(
          cell.annotate({ description: 'What it comes to after the merge, when both sides moved it' }),
        ),
        changedBy: Schema.optional(Schema.String.annotate({ description: 'Who changed it in the file since' })),
        changedAt: Schema.optional(Schema.String),
        suggests: Schema.optional(
          Schema.String.annotate({
            description: 'What an agent suggests to choose, or cannot_tell. Then a person decides',
          }),
        ),
        suggestsWhy: Schema.optional(Schema.String),
        suggestedBy: Schema.optional(Schema.String),
        choices: Schema.optional(
          Schema.Array(Schema.String).annotate({
            description: 'What decide takes for this item. Without it: main or draft',
          }),
        ),
        choice: Schema.optional(Schema.String.annotate({ description: 'What was decided. Without it, this is open' })),
        decidedBy: Schema.optional(Schema.String),
        decidedVia: Schema.optional(word(['web', 'agent'])),
        decidedWhy: Schema.optional(Schema.String.annotate({ description: 'The reason of the agent that decided' })),
        handedOverBy: Schema.optional(Schema.String.annotate({ description: 'Who let the agent decide' })),
      }),
    ),
  ),
  draft: Schema.optional(id),
  draftState: Schema.optional(word(['private', 'review', 'merged', 'closed'])),
  fileRevision: Schema.optional(
    version.annotate({
      description:
        'The version of the file itself, beside which the draft was looked at. Send it as baseRevision to merge',
    }),
  ),
  youMay: Schema.optional(
    word(['decide', 'suggest']).annotate({
      description: 'What decide does here when you call it: decide, or only suggest',
    }),
  ),
  handedOver: Schema.optional(
    giving({ by: Schema.String, at: Schema.String }).annotate({
      description: 'Who lets agents decide this review, and since when',
    }),
  ),
  review: Schema.optional(
    id.annotate({ description: 'Pass to merge to require the inspected revisions of all accessible draft files' }),
  ),
  alsoIn: Schema.optional(
    Schema.Array(
      giving({
        id,
        title: Schema.String,
        open: Schema.Int,
        revision: Schema.optional(version),
        fileRevision: Schema.optional(version),
      }),
    ).annotate({ description: 'Other accessible files in this draft including those without conflicts' }),
  ),
  approval: Schema.optional(word(['waiting', 'approved', 'declined', 'expired', 'withdrawn'])),
  approvalUrl: Schema.optional(Schema.String),
  ...answer,
}).annotate(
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
