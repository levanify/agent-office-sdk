import { subjectFields } from './subject-index.ts'
import { publicationFields } from './publication.ts'
import { plain, cell, inspectedCell } from './cell-reply.ts'
export { plain, cell, contentCell, inspectedCell, type CellReply } from './cell-reply.ts'
import { documentControl } from './document-control.ts'
import { documentBookmark } from './document-bookmark.ts'
import { documentNote } from './document-note.ts'
import { equations } from './document-equation.ts'
import { pdfReply, pdfLayerReply } from './pdf-reply.ts'
export type { PdfReply, PdfLayerReply } from './pdf-reply.ts'
import { buildFields } from './build-fields.ts'
import { hyperlinks, navigation } from './hyperlink-fields.ts'
import { Schema } from 'effect'
import { byDefault } from './by-default.ts'
import { documentDrawing } from './document-drawing.ts'
import { documentPicture } from './document-picture.ts'
import { documentCell } from './document-cell.ts'
import { documentParagraph } from './document-paragraph.ts'
import { documentSection, wordCount } from './document-section.ts'
import { shapeInspection } from './shape-inspection.ts'
import { picturePlacement } from './picture-placement.ts'
import { forms, giving, taking, word } from './action.ts'
import { kinds } from './file-formats.ts'
export { kinds }

export const id = Schema.String.check(Schema.isMaxLength(200)).annotate({
  description: 'An ID we gave you. Do not take it apart',
})
export const version = Schema.Natural
export const callId = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100)).annotate({
  description:
    'Your own ID for this call. Sending it again does nothing twice. It begins with the generation that our replies show, such as g1-',
})
export const request = id.annotate({
  description:
    'Our ID of the work that this call belongs to. Every reply has it. Send it with everything you do for one request of the person',
})
export const seen = Schema.String.check(Schema.isMaxLength(500)).annotate({
  description: 'What you have been shown up to this reply. Send it with your next call',
})
export const had = Schema.Array(seen).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)).annotate({
  description: 'The "seen" of the last reply you have. Name several if you read several things at the same time',
})
export const page = {
  after: Schema.optional(
    Schema.String.check(Schema.isMaxLength(2_000)).annotate({ description: 'Where the last page ended' }),
  ),
  limit: byDefault(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(500)), 100),
}
export const basis = { request: Schema.optional(request), seen: Schema.optional(had) }
export const based = { request, seen: had }
export const answer = {
  request,
  seen,
  generation: Schema.String.annotate({ description: 'Begin your next changeId with it' }),
}

export const type = word([...kinds, 'workspace'])
export const lately = {
  at: Schema.optional(Schema.String.annotate({ description: 'When this file last changed' })),
  by: Schema.optional(
    Schema.String.annotate({ description: 'Who changed it last. Only for those who may see its history' }),
  ),
  review: Schema.optional(id.annotate({ description: 'A draft of it that waits for decisions. Read it with draft' })),
}
export const status = word(['done', 'waiting_for_approval'])
export const next = Schema.optional(Schema.String)
export const taken = { change: Schema.optional(id.annotate({ description: 'Our ID of this change. Give it to undo' })) }
export const outcome = { done: ['change'], waiting_for_approval: ['approvalUrl'] }
export const answered = giving({
  status,
  revision: Schema.optional(Schema.Int),
  approvalUrl: Schema.optional(Schema.String),
  ...taken,
  ...answer,
}).annotate(forms('status', outcome, ['revision?']))

const fontRange = giving({
  from: Schema.Natural,
  to: Schema.Natural,
  font: Schema.String,
  size: Schema.Finite,
  bold: Schema.Boolean,
  italic: Schema.Boolean,
  colour: Schema.optional(Schema.String),
  raised: Schema.optional(word(['super', 'sub'])),
  highlight: Schema.optional(Schema.String),
  strike: Schema.optional(Schema.Boolean),
})
export const contentEntries = Schema.optional(
  Schema.Array(
    giving({
      ...publicationFields,
      ...subjectFields,
      place: Schema.String,
      text: Schema.String,
      id: Schema.optional(Schema.String),
      kind: Schema.optional(Schema.String),
      picture: picturePlacement,
      ...shapeInspection,
      hyperlinks,
      navigation,
      ...buildFields,
    }),
  ),
)
export const inspectedObjects = Schema.optional(
  Schema.Array(
    giving({
      ...publicationFields,
      ...subjectFields,
      id: Schema.String,
      place: Schema.String,
      kind: Schema.String,
      text: Schema.optional(Schema.String),
      pdf: Schema.optional(
        pdfReply.annotate({
          description: 'Selected PDF page, drawing dimensions, PDF-to-drawing matrix and fidelity warnings',
        }),
      ),
      pdfLayer: Schema.optional(
        pdfLayerReply.annotate({
          description:
            'PDF layer name, screen visibility, print visibility, lock and one-based position in the layer list',
        }),
      ),
      picture: picturePlacement,
      ...shapeInspection,
      runs: Schema.optional(Schema.Array(fontRange)),
      lineNumbers: Schema.optional(
        giving({
          step: Schema.Int.check(Schema.isGreaterThan(0)),
          start: Schema.Int.check(Schema.isGreaterThan(0)),
          restart: word(['page', 'section', 'continuous']),
          suppressed: Schema.Boolean,
        }).annotate({
          description: 'Section line numbering for a body paragraph. Suppressed paragraphs are omitted from the count.',
        }),
      ),
      task: Schema.optional(
        giving({ checked: Schema.Boolean, label: Schema.String }).annotate({
          description: 'Document checklist state and its label without the checkbox. Pass this item ID to setList.',
        }),
      ),
      documentParagraph: Schema.optional(documentParagraph),
      documentSection: Schema.optional(documentSection),
      wordCount: Schema.optional(wordCount),
      documentCell: Schema.optional(documentCell),
      wordFields: Schema.optional(
        Schema.Array(
          giving({
            code: Schema.String.check(Schema.isMaxLength(1024)),
            cached: Schema.String.check(Schema.isMaxLength(1024)),
            state: word(['current', 'stale', 'unsupported', 'locked', 'time-dependent', 'layout', 'contents']),
          }),
        ),
      ),
      fragment: Schema.optional(
        giving({
          name: Schema.String,
          parameters: Schema.Array(Schema.String),
          blocks: Schema.Int.check(Schema.isGreaterThan(0)),
        }).annotate({
          description:
            'Saved document fragment at @fragments. Insert it with buildingBlock and every listed parameter.',
        }),
      ),
      slot: Schema.optional(
        giving({
          name: Schema.String,
          type: word(['text', 'number', 'date', 'rows']),
          state: word(['empty', 'filled', 'blank', 'invalid']),
          optional: Schema.optional(Schema.Boolean),
          format: Schema.optional(Schema.String),
          section: Schema.optional(Schema.String),
          fields: Schema.optional(Schema.Array(Schema.String)),
          rows: Schema.optional(Schema.Int),
          dataRevision: Schema.optional(Schema.Int),
        }).annotate({ description: 'Template slot or repeated section at @slots. Fill it by name with populate.' }),
      ),
      documentPicture: Schema.optional(documentPicture),
      equations: Schema.optional(equations),
      documentNote: Schema.optional(documentNote),
      bookmark: Schema.optional(documentBookmark),
      documentControl: Schema.optional(documentControl),
      documentDrawing: Schema.optional(documentDrawing),
      cell: Schema.optional(inspectedCell),
      numberFormat: Schema.optional(Schema.String),
    }),
  ),
)
export const decision = giving({
  place: Schema.String,
  choice: Schema.String,
  choices: Schema.Array(Schema.String).annotate({
    description: 'What there was to choose from. With only one, somebody looked at it and went on',
  }),
  by: Schema.String,
  via: word(['web', 'agent']),
  why: Schema.optional(Schema.String),
  handedOverBy: Schema.optional(Schema.String.annotate({ description: 'Who let the agent decide' })),
})

export const linkState = ['current', 'changed', 'gone', 'not_visible_to_you', 'not_checked_yet'] as const
export const traceState = [...linkState, 'cited', 'no_source', 'calculated'] as const
export const stateWords: Readonly<Record<string, string>> = {
  may_be_old: 'may be old',
  out_of_date: 'is out of date',
  missing: 'is missing',
  changed: 'is not what its source says now',
  gone: 'comes from a place that is not there any more',
  not_checked_yet: 'has not been checked yet',
}
export const staleNumbers = {
  notCurrent: Schema.Array(
    giving({
      place: Schema.String,
      state: word([...linkState, 'may_be_old', 'out_of_date', 'missing']).annotate({
        description:
          'changed: its source says something else now, which updateLinks brings in. gone: its source is not there any more. The others are results that could not be calculated',
      }),
      lastKnown: Schema.optional(plain.annotate({ description: 'What stands here' })),
      now: Schema.optional(Schema.String.annotate({ description: 'What the source says now' })),
      from: Schema.optional(Schema.String),
      confirmable: Schema.optional(
        Schema.Boolean.annotate({
          description: 'A person can confirm this input at this revision. Other warnings cannot be confirmed directly',
        }),
      ),
      formulaRemoved: Schema.optional(
        Schema.Boolean.annotate({
          description: 'Its formula was left out of this copy, as it could hide the missing number',
        }),
      ),
    }),
  ).annotate({
    description: 'Numbers in it that are old, missing or not what their source says now. Say so to whoever gets them',
  }),
  notCheckable: Schema.optional(
    Schema.Int.annotate({
      description:
        'How many numbers here come from files that you may not open, so we cannot say whether they are current',
    }),
  ),
}

export const dependents = Schema.optional(
  giving({
    files: Schema.Array(
      giving({
        id,
        title: Schema.String,
        type,
        revision: Schema.Int,
        numbers: Schema.Int.annotate({ description: 'How many of its linked numbers are not current' }),
      }),
    ).check(Schema.isMaxLength(500)),
    more: Schema.optional(
      Schema.Int.annotate({
        description: 'How many more files there are. Read this file with what: "dependents" to get them all',
      }),
    ),
    todo: Schema.String,
  }).annotate({
    description: 'Other files that show numbers which are different now, and how to bring them up to date',
  }),
)

export const told = {
  moved: Schema.optional(
    Schema.Int.annotate({
      description: 'How many calculated results of a spreadsheet are different now, also those that are not listed',
    }),
  ),
  changes: Schema.optional(
    Schema.Array(
      giving({
        id: Schema.optional(id.annotate({ description: 'Its file, when more than one changed' })),
        place: Schema.String,
        was: Schema.optional(Schema.String.annotate({ description: 'What stood there before' })),
        now: Schema.optional(cell),
        text: Schema.optional(Schema.String),
        wrote: Schema.optional(
          Schema.Boolean.annotate({
            description: 'The call wrote it. Without it, the place changed because of the call',
          }),
        ),
      }),
    )
      .check(Schema.isMaxLength(200))
      .annotate({
        description:
          'What you had read and moved comes first, the largest move first. What the call itself wrote comes last, and is short',
      }),
  ),
  errors: Schema.optional(
    Schema.Array(giving({ id: Schema.optional(id), place: Schema.String, error: Schema.String }))
      .check(Schema.isMaxLength(200))
      .annotate({ description: 'Results that are an error now' }),
  ),
  dependents,
  notes: Schema.optional(Schema.Array(Schema.String).check(Schema.isMaxLength(100))),
}
export const toldFields = ['moved?', 'changes?', 'errors?', 'dependents?', 'notes?']

export const at = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
  description: 'Such as Revenue!C12, or an ID',
})
const rawEdit = giving({ edit: Schema.String.check(Schema.isMaxLength(60)) })
export const editBatch = Schema.Array(rawEdit).check(Schema.isMinLength(1), Schema.isMaxLength(1_000))
export const moving = Schema.Union([
  taking({
    kind: Schema.Literal('give'),
    to: Schema.String.check(Schema.isMaxLength(500)).annotate({
      description: 'The ID of a person, a group or an organisation, as the list of people gives it',
    }),
    role: Schema.Literals(['viewer', 'commenter', 'editor', 'owner']),
  }),
  taking({ kind: Schema.Literal('remove'), from: Schema.String.check(Schema.isMaxLength(500)) }),
  taking({ kind: Schema.Literal('restrict'), on: Schema.Boolean }),
  taking({ kind: Schema.Literal('move'), to: id }),
])
