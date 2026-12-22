import { documentControl } from './document-control.ts'
import { documentBookmark } from './document-bookmark.ts'
import { documentNote } from './document-note.ts'
import { equations } from './document-equation.ts'
import { rowOutline } from './record-outline.ts'
import { recordHighlight } from './record-highlight.ts'
import { tableFieldOf } from './table-field.ts'
import { pdfReply, pdfLayerReply } from './pdf-reply.ts'
export type { PdfReply, PdfLayerReply } from './pdf-reply.ts'
import { hyperlinks } from './hyperlink-fields.ts'
import { z } from 'zod'
import { shownDetail } from './record-detail.ts'
import { subtotal } from './record-group.ts'
import { documentDrawing } from './document-drawing.ts'
import { documentPicture } from './document-picture.ts'
import { documentCell } from './document-cell.ts'
import { spillBlocker } from './spill-address.ts'
import { frameAppearance, picture, ink, edge } from './board-media.ts'
import { frozen } from './refusal.ts'
import { shapeInspection } from './shape-inspection.ts'
import { picturePlacement } from './picture-placement.ts'
import { forms, giving, taking, word } from './action.ts'

export const fileKinds = ['spreadsheet', 'deck', 'document'] as const
export const artifactKinds = [...fileKinds, 'board', 'records', 'pdf'] as const
export type ArtifactKind = (typeof artifactKinds)[number]
export const kinds = [...artifactKinds, 'folder'] as const
export type FileKind = (typeof fileKinds)[number]

export const fileFormats = frozen({
  spreadsheet: {
    title: 'Spreadsheet',
    icon: 'sheet',
    office: 'Excel file',
    csv: true,
    endings: ['xlsx', 'xlsm', 'xltx', 'csv', 'tsv'],
  },
  deck: {
    title: 'Deck',
    icon: 'deck',
    office: 'PowerPoint file',
    csv: false,
    endings: ['pptx', 'potx', 'ppsx', 'pptm', 'potm', 'ppsm'],
  },
  document: {
    title: 'Document',
    icon: 'doc',
    office: 'Word file',
    csv: false,
    endings: ['docx', 'docm', 'dotx', 'dotm'],
  },
} as const satisfies Record<
  FileKind,
  {
    readonly title: string
    readonly icon: string
    readonly office: string
    readonly csv: boolean
    readonly endings: readonly string[]
  }
>)
export function fileKindForName(name: string): FileKind | undefined {
  const dot = name.lastIndexOf('.')
  if (dot < 0) return undefined
  const ending = name.slice(dot + 1).toLowerCase()
  return fileKinds.find((kind) => fileFormats[kind].endings.some((item) => item === ending))
}

export const id = z.string().max(200).describe('An ID we gave you. Do not take it apart')
export const version = z.int().nonnegative()
export const callId = z
  .string()
  .min(1)
  .max(100)
  .describe(
    'Your own ID for this call. Sending it again does nothing twice. It begins with the generation that our replies show, such as g1-',
  )
export const request = id.describe(
  'Our ID of the work that this call belongs to. Every reply has it. Send it with everything you do for one request of the person',
)
export const seen = z
  .string()
  .max(500)
  .describe('What you have been shown up to this reply. Send it with your next call')
export const had = z
  .array(seen)
  .min(1)
  .max(1_000)
  .describe('The "seen" of the last reply you have. Name several if you read several things at the same time')
export const page = {
  after: z.string().max(2_000).optional().describe('Where the last page ended'),
  limit: z.int().min(1).max(500).default(100),
}
export const basis = { request: request.optional(), seen: had.optional() }
export const based = { request, seen: had }
export const answer = { request, seen, generation: z.string().describe('Begin your next changeId with it') }

export const type = word([...kinds, 'workspace'])
export const lately = {
  at: z.string().optional().describe('When this file last changed'),
  by: z.string().optional().describe('Who changed it last. Only for those who may see its history'),
  review: id.optional().describe('A draft of it that waits for decisions. Read it with draft'),
}
export const status = word(['done', 'waiting_for_approval'])
export const next = z.string().optional()
export const taken = { change: id.optional().describe('Our ID of this change. Give it to undo') }
export const outcome = { done: ['change'], waiting_for_approval: ['approvalUrl'] }
export const answered = giving({
  status,
  revision: z.int().optional(),
  approvalUrl: z.string().optional(),
  ...taken,
  ...answer,
}).meta(forms('status', outcome, ['revision?']))

export const plain = z.union([z.string(), z.number(), z.boolean(), z.null()])
const cellForms = (...extra: string[]) =>
  forms(
    'state',
    {
      empty: [],
      typed: ['value/error', 'runs?'],
      calculated: ['value/error', 'spillBlocker?'],
      saved: ['value/error', 'spillBlocker?'],
      may_be_old: ['lastKnown'],
      out_of_date: ['lastKnown'],
      missing: [],
    },
    ['shown?', 'asOf?', 'formula?', 'checkbox?', 'sparkline?', 'structure?', 'protection?', ...extra],
  )
export const cell = giving({
  spillBlocker,
  structure: giving({ allowed: z.array(z.string()), managed: z.boolean() }).optional(),
  protection: giving({ allowed: z.array(z.string()), locked: z.boolean() }).optional(),
  sparkline: giving({
    kind: word(['line', 'column', 'winLoss']),
    source: z.string(),
    shared: z.boolean(),
    empty: word(['gap', 'zero', 'span']),
    markers: z.boolean(),
    axis: z.boolean(),
  }).optional(),
  checkbox: giving({ checked: z.string(), unchecked: z.string(), on: z.boolean() }).optional(),
  runs: z
    .array(
      giving({
        text: z.string(),
        font: giving({
          name: z.string().optional(),
          size: z.number().optional(),
          bold: z.boolean().optional(),
          italic: z.boolean().optional(),
          strike: z.boolean().optional(),
          underline: word(['none', 'single', 'double']).optional(),
          colour: z.string().optional(),
          raised: word(['none', 'superscript', 'subscript']).optional(),
        }).optional(),
      }),
    )
    .optional(),
  state: word(['empty', 'typed', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']),
  value: plain.optional(),
  shown: z.string().optional(),
  lastKnown: plain.optional(),
  asOf: z.string().optional(),
  error: z.string().optional(),
  formula: z.string().optional(),
}).meta(cellForms())
export const contentCell = cell
  .extend({
    rangeAccess: z
      .enum(['allowed', 'denied'])
      .optional()
      .describe(
        'Your permission to edit a cell value in a restricted range. Includes file role, connection and sheet protection. Other edit checks still apply.',
      ),
  })
  .meta(cellForms('rangeAccess?'))
export const inspectedCell = contentCell
  .extend({ note: z.string().optional() })
  .meta(cellForms('rangeAccess?', 'note?'))
export type CellReply = z.infer<typeof inspectedCell>

const fontRange = giving({
  from: z.int().nonnegative(),
  to: z.int().nonnegative(),
  font: z.string(),
  size: z.number(),
  bold: z.boolean(),
  italic: z.boolean(),
  colour: z.string().optional(),
  raised: z.enum(['super', 'sub']).optional(),
  highlight: z.string().optional(),
  strike: z.boolean().optional(),
})
const frameReply = giving({
  ...frameAppearance.shape,
  parent: id.nullable(),
  x: z.number(),
  y: z.number(),
  width: z.number().positive(),
  height: z.number().positive(),
  clip: z.boolean(),
  locked: z.boolean(),
  picture,
  ink,
})
export type FrameReply = Readonly<z.infer<typeof frameReply>>
const tableField = tableFieldOf(id)
const contactRecord = giving({
  outline: rowOutline(id).optional(),
  highlight: recordHighlight.optional(),
  detail: shownDetail.optional(),
  groups: z.array(subtotal).readonly().optional(),
  frozen: z.int().nonnegative().optional(),
  table: id,
  cells: z.array(giving({ field: id, kind: z.string(), display: z.string().nullable(), value: plain })),
})
export type TableFieldReply = Readonly<z.infer<typeof tableField>>
export type RecordReply = Readonly<z.infer<typeof contactRecord>>
export const contentEntries = z
  .array(
    giving({
      place: z.string(),
      text: z.string(),
      id: z.string().optional(),
      kind: z.string().optional(),
      picture: picturePlacement,
      ...shapeInspection,
      hyperlinks,
    }),
  )
  .optional()
export const inspectedObjects = z
  .array(
    giving({
      id: z.string(),
      place: z.string(),
      kind: z.string(),
      text: z.string().optional(),
      fields: z
        .array(tableField)
        .optional()
        .describe('Table schema in field order. Use the table ID as place to read its records'),
      record: contactRecord
        .optional()
        .describe('Cells with original display and validated value. Use this object’s place to reread the record'),
      pdf: pdfReply
        .optional()
        .describe('Selected PDF page, drawing dimensions, PDF-to-drawing matrix and fidelity warnings'),
      pdfLayer: pdfLayerReply
        .optional()
        .describe('PDF layer name, screen visibility, print visibility, lock and one-based position in the layer list'),
      frame: frameReply
        .optional()
        .describe('Board frame in world coordinates, with its stable parent ID or null at the root'),
      picture: picturePlacement,
      ...shapeInspection,
      edge,
      runs: z.array(fontRange).optional(),
      lineNumbers: giving({
        step: z.int().positive(),
        start: z.int().positive(),
        restart: z.enum(['page', 'section', 'continuous']),
        suppressed: z.boolean(),
      })
        .optional()
        .describe('Section line numbering for a body paragraph. Suppressed paragraphs are omitted from the count.'),
      task: giving({ checked: z.boolean(), label: z.string() })
        .optional()
        .describe('Document checklist state and its label without the checkbox. Pass this item ID to setList.'),
      documentCell: documentCell.optional(),
      documentPicture: documentPicture.optional(),
      equations: equations.optional(),
      documentNote: documentNote.optional(),
      bookmark: documentBookmark.optional(),
      documentControl: documentControl.optional(),
      documentDrawing: documentDrawing.optional(),
      cell: inspectedCell.optional(),
      numberFormat: z.string().optional(),
    }),
  )
  .optional()
export const decision = giving({
  place: z.string(),
  choice: z.string(),
  choices: z
    .array(z.string())
    .describe('What there was to choose from. With only one, somebody looked at it and went on'),
  by: z.string(),
  via: word(['web', 'agent']),
  why: z.string().optional(),
  handedOverBy: z.string().optional().describe('Who let the agent decide'),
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
  notCurrent: z
    .array(
      giving({
        place: z.string(),
        state: word([...linkState, 'may_be_old', 'out_of_date', 'missing']).describe(
          'changed: its source says something else now, which updateLinks brings in. gone: its source is not there any more. The others are results that could not be calculated',
        ),
        lastKnown: plain.optional().describe('What stands here'),
        now: z.string().optional().describe('What the source says now'),
        from: z.string().optional(),
        confirmable: z
          .boolean()
          .optional()
          .describe('A person can confirm this input at this revision. Other warnings cannot be confirmed directly'),
        formulaRemoved: z
          .boolean()
          .optional()
          .describe('Its formula was left out of this copy, as it could hide the missing number'),
      }),
    )
    .describe('Numbers in it that are old, missing or not what their source says now. Say so to whoever gets them'),
  notCheckable: z
    .int()
    .optional()
    .describe('How many numbers here come from files that you may not open, so we cannot say whether they are current'),
}

export const dependents = giving({
  files: z
    .array(
      giving({
        id,
        title: z.string(),
        type,
        revision: z.int(),
        numbers: z.int().describe('How many of its linked numbers are not current'),
      }),
    )
    .max(500),
  more: z
    .int()
    .optional()
    .describe('How many more files there are. Read this file with what: "dependents" to get them all'),
  todo: z.string(),
})
  .optional()
  .describe('Other files that show numbers which are different now, and how to bring them up to date')

export const told = {
  moved: z
    .int()
    .optional()
    .describe('How many calculated results of a spreadsheet are different now, also those that are not listed'),
  changes: z
    .array(
      giving({
        id: id.optional().describe('Its file, when more than one changed'),
        place: z.string(),
        was: z.string().optional().describe('What stood there before'),
        now: cell.optional(),
        text: z.string().optional(),
        wrote: z.boolean().optional().describe('The call wrote it. Without it, the place changed because of the call'),
      }),
    )
    .max(200)
    .optional()
    .describe(
      'What you had read and moved comes first, the largest move first. What the call itself wrote comes last, and is short',
    ),
  errors: z
    .array(giving({ id: id.optional(), place: z.string(), error: z.string() }))
    .max(200)
    .optional()
    .describe('Results that are an error now'),
  dependents,
  notes: z.array(z.string()).max(100).optional(),
}
export const toldFields = ['moved?', 'changes?', 'errors?', 'dependents?', 'notes?']

export const at = z.string().min(1).max(2_000).describe('Such as Revenue!C12, or an ID')
const rawEdit = z.looseObject({ edit: z.string().max(60) })
export const editBatch = z.array(rawEdit).min(1).max(1_000)
export const moving = z.union([
  taking({
    kind: z.literal('give'),
    to: z.string().max(500).describe("An email address or a person's ID"),
    role: z.enum(['viewer', 'commenter', 'editor', 'owner']),
  }),
  taking({ kind: z.literal('remove'), from: z.string().max(500) }),
  taking({ kind: z.literal('restrict'), on: z.boolean() }),
  taking({ kind: z.literal('move'), to: id }),
])
