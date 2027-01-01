import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
import { inspectedCell } from './cell-reply.ts'
import { subjectFields } from './subject-index.ts'
import { publicationFields } from './publication.ts'
import { documentControl } from './document-control.ts'
import { documentBookmark } from './document-bookmark.ts'
import { documentNote } from './document-note.ts'
import { equations } from './document-equation.ts'
import { pdfReply, pdfLayerReply } from './pdf-reply.ts'
import { buildFields } from './build-fields.ts'
import { hyperlinks, navigation } from './hyperlink-fields.ts'
import { documentDrawing } from './document-drawing.ts'
import { documentPicture } from './document-picture.ts'
import { documentCell } from './document-cell.ts'
import { documentParagraph } from './document-paragraph.ts'
import { documentSection, wordCount } from './document-section.ts'
import { shapeInspection } from './shape-inspection.ts'
import { picturePlacement } from './picture-placement.ts'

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
      pdf: Schema.optional(pdfReply).annotate({
        description: 'Selected PDF page, drawing dimensions, PDF-to-drawing matrix and fidelity warnings',
      }),
      pdfLayer: Schema.optional(pdfLayerReply).annotate({
        description:
          'PDF layer name, screen visibility, print visibility, lock and one-based position in the layer list',
      }),
      picture: picturePlacement,
      ...shapeInspection,
      runs: Schema.optional(Schema.Array(fontRange)),
      lineNumbers: Schema.optional(
        giving({
          step: Schema.Int.check(Schema.isGreaterThan(0)),
          start: Schema.Int.check(Schema.isGreaterThan(0)),
          restart: word(['page', 'section', 'continuous']),
          suppressed: Schema.Boolean,
        }),
      ).annotate({
        description: 'Section line numbering for a body paragraph. Suppressed paragraphs are omitted from the count.',
      }),
      task: Schema.optional(giving({ checked: Schema.Boolean, label: Schema.String })).annotate({
        description: 'Document checklist state and its label without the checkbox. Pass this item ID to setList.',
      }),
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
        }),
      ).annotate({
        description: 'Saved document fragment at @fragments. Insert it with buildingBlock and every listed parameter.',
      }),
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
        }),
      ).annotate({ description: 'Template slot or repeated section at @slots. Fill it by name with populate.' }),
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
