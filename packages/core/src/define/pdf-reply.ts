import { pdfField } from './pdf-field.ts'
import { z } from 'zod'
import { giving } from './action.ts'
const imagePosition = giving({
  clip: giving({
    x: z.number().min(0).lt(1),
    y: z.number().min(0).lt(1),
    width: z.number().positive().max(1),
    height: z.number().positive().max(1),
  })
    .optional()
    .describe('Visible rectangle as fractions of the full picture from its top left'),
  id: z
    .string()
    .max(64)
    .regex(/^i_[0-9A-Za-z]+$/),
  angle: z.number().nonnegative().lt(360),
  matrix: z.array(z.number()).length(6).readonly(),
})
const storyRange = giving({
  start: z.int().nonnegative(),
  end: z.int().positive(),
  font: z.literal('Courier'),
  weight: z.enum(['normal', 'bold']),
  color: z.string().regex(/^#[a-f0-9]{6}$/),
})
const importedText = giving({
  text: z.string().min(1).max(4096),
  font: z.string().max(32),
  size: z.number().positive(),
})
const sample = giving({ x: z.number(), y: z.number(), pressure: z.number().min(0).max(1) })
const reviewState = z.enum(['open', 'accepted', 'rejected', 'resolved'])
const reviewEntry = giving({
  id: z
    .string()
    .max(96)
    .regex(/^v_[a-zA-Z0-9]+$/),
  author: z.string().min(1).max(192),
  at: z.string().max(40).datetime({ local: true, offset: true }),
  before: reviewState,
  state: reviewState,
  reply: z.string().min(1).max(192).optional(),
})
const area = giving({ x: z.number(), y: z.number(), width: z.number().nonnegative(), height: z.number().nonnegative() })
export const pdfReply = giving({
  line: giving({
    text: z.string().max(20000),
    box: area,
    font: z.string().max(256),
    size: z.number().nonnegative(),
    color: z.string().regex(/^#[0-9A-F]{6}$/),
    bold: z.boolean(),
    italic: z.boolean(),
    angle: z.number(),
    paragraph: z.string().max(20),
  })
    .optional()
    .describe('One line of page text with its box in points from the visible top left'),
  picture: giving({
    box: area,
    pixels: giving({ width: z.int().nonnegative(), height: z.int().nonnegative() }),
    angle: z.number(),
  })
    .optional()
    .describe('One picture on the page with its box in points from the visible top left'),
  review: giving({
    thread: z.string().regex(/^t_[ak][1-9][0-9]{0,8}$/),
    annotation: z.string().regex(/^[ak]_[1-9][0-9]{0,8}$/),
    kind: z.enum(['highlight', 'underline', 'strike', 'ink', 'stamp']),
    state: reviewState,
    entries: z.array(reviewEntry).max(64).readonly(),
  })
    .optional()
    .describe('Ordered replies and review decisions from the file. Imported display names do not verify identity.'),
  annotation: z
    .discriminatedUnion('kind', [
      giving({
        kind: z.literal('ink'),
        paths: z.array(z.array(sample).min(2).max(512).readonly()).min(1).max(16).readonly(),
        stroke: giving({ color: z.string().regex(/^#[0-9A-Fa-f]{6}$/), width: z.number().min(0.25).max(12) }),
      }),
      giving({
        kind: z.literal('stamp'),
        template: z.enum(['DRAFT', 'PAID', 'RECEIVED']),
        date: z.iso.date(),
        verified: z.literal(false),
        box: giving({ x: z.number(), y: z.number(), width: z.number().positive(), height: z.number().positive() }),
      }),
    ])
    .optional()
    .describe('Ink or a visual stamp in displayed page points. A stamp is not a verified signature.'),
  field: pdfField.optional().describe('One AcroForm field with all visible widgets in original PDF coordinates'),
  markup: giving({
    kind: z.enum(['highlight', 'underline', 'strike']),
    color: z.string().regex(/^#[0-9A-Fa-f]{6}$/),
    thickness: z.number().min(0.25).max(4).optional(),
    quads: z.array(z.array(z.number()).length(8).readonly()).min(1).max(256).readonly(),
  })
    .optional()
    .describe('Text markup over visible glyphs in displayed page points'),
  placement: giving({
    clip: giving({
      x: z.int().nonnegative(),
      y: z.int().nonnegative(),
      width: z.int().positive(),
      height: z.int().positive(),
    })
      .optional()
      .describe('A reversible crop in source pixels from the top left. The full image remains recoverable.'),
    box: giving({
      x: z.int().nonnegative(),
      y: z.int().nonnegative(),
      width: z.int().positive(),
      height: z.int().positive(),
    }),
    pixels: giving({ width: z.int().positive(), height: z.int().positive() }),
    angle: z.number().nonnegative().lt(360),
  })
    .optional()
    .describe(
      'Managed picture box from the crop top left before page rotation, intrinsic pixel size and clockwise angle',
    ),
  run: importedText.optional().describe('Visible editable imported text, original font and point size'),
  hit: giving({
    runId: z.string().regex(/^r_[0-9A-Za-z]+$/),
    page: z.int().positive(),
    start: z.int().nonnegative(),
    end: z.int().positive(),
    text: z.string().min(1).max(256),
    font: z.string().max(32),
    size: z.number().positive(),
    advance: z.number().positive(),
    quads: z.array(z.array(z.number()).length(8).readonly()).min(1).max(256).readonly(),
  })
    .optional()
    .describe(
      'Reviewed imported glyphs, offsets, font and width. Apply the complete ordered hit list at this revision.',
    ),
  story: giving({
    box: giving({
      x: z.int().nonnegative(),
      y: z.int().nonnegative(),
      width: z.int().positive(),
      height: z.int().positive(),
    }),
    text: z.string().min(1).max(4096),
    size: z.int().positive().max(144),
    font: z.literal('Courier'),
    fit: z.enum(['strict', 'wrap']),
    styles: z.array(storyRange).max(128).readonly(),
    lines: z
      .array(giving({ start: z.int().nonnegative(), baseline: z.number().positive(), width: z.number().nonnegative() }))
      .min(1)
      .max(128)
      .readonly(),
  })
    .optional()
    .describe(
      'Editable Courier story with box and baselines measured in points from the visible top left, and end-exclusive ranges',
    ),
  arrangement: giving({
    bates: z.string().min(1).max(33).optional(),
    pictures: z.array(z.string().max(64)).max(128).readonly().optional(),
    watermarks: z
      .array(
        giving({
          all: z.boolean(),
          layer: z.enum(['background', 'foreground']),
          asset: z.union([giving({ text: z.string().min(1).max(64) }), giving({ image: z.string().max(64) })]),
          opacity: z.number().min(0.01).max(1),
        }),
      )
      .max(2)
      .readonly()
      .optional(),
    running: giving({
      header: z.string().max(240),
      footer: z.string().max(240),
      template: giving({
        all: z.boolean(),
        header: z.string().max(120),
        footer: z.string().max(120),
        number: giving({ start: z.int().min(0).max(999990000), padding: z.int().min(1).max(9) }),
      }),
    })
      .optional()
      .describe('Resolved running text plus the template for all pages or only pages where it appears'),
    angle: z.int().min(0).max(270).multipleOf(90),
    unit: z.number().positive(),
    media: z.array(z.number()).length(4).readonly().optional(),
    crop: z.array(z.number()).length(4).readonly(),
    bookmarks: z.array(z.int().positive()).max(512).readonly(),
    links: z.array(z.string()).max(4096).readonly(),
    destinations: z.array(z.string()).max(4096).readonly(),
    fields: z.enum(['none', 'unsupported']),
  })
    .optional()
    .describe(
      'Effective page orientation, PDF crop and user unit, incoming bookmark numbers, annotation IDs and named destinations, and form handling status',
    ),
  link: giving({
    target: z.int().positive().optional(),
    name: z
      .string()
      .regex(/^[A-Za-z][A-Za-z0-9_-]{0,63}$/)
      .optional(),
    url: z
      .string()
      .regex(/^https?:\/\/[!-~]+$/)
      .max(2000)
      .optional(),
    region: giving({ left: z.int(), bottom: z.int(), right: z.int(), top: z.int() }),
    bounds: z
      .array(z.number().nonnegative())
      .length(4)
      .refine((values) => (values[2] ?? 0) > 0 && (values[3] ?? 0) > 0)
      .readonly(),
  })
    .refine((item) =>
      item.url === undefined ? item.target !== undefined : item.target === undefined && item.name === undefined,
    )
    .optional()
    .describe('Page, named or passive web destination and visible left, top, width and height in displayed points'),
  bookmark: giving({ title: z.string().min(1).max(200), depth: z.int().min(0).max(15) })
    .optional()
    .describe('Bookmark title and zero-based outline depth, in reading order'),
  letters: giving({
    text: z.string().max(20000),
    start: z.int().nonnegative(),
    y: z.number(),
    height: z.number().nonnegative(),
    at: z.array(z.number()).readonly(),
    countsSpaces: z.boolean(),
  })
    .optional()
    .describe(
      'One row of selectable letters: the left edge of every character, then the right edge of the last, in points from the visible top left. start is the number of letters before it on the page, with spaces only when countsSpaces is true',
    ),
  match: giving({
    text: z.string().min(1).max(256),
    quads: z.array(z.array(z.number()).length(8).readonly()).min(1).max(256).readonly(),
  })
    .optional()
    .describe('Visible matched text and one quadrilateral per glyph in displayed PDF page points'),
  images: z
    .array(imagePosition)
    .max(128)
    .readonly()
    .optional()
    .describe('Managed picture ID, local clockwise angle and unit square to page drawing matrix in painting order'),
  page: z.int().positive(),
  width: z.number().positive(),
  height: z.number().positive(),
  matrix: z.array(z.number()).length(6).readonly(),
  warnings: z.array(z.string()).readonly(),
})
export type PdfReply = Readonly<z.infer<typeof pdfReply>>

export const pdfLayerReply = giving({
  name: z.string().min(1).max(200),
  view: z.boolean(),
  print: z.boolean(),
  locked: z.boolean(),
  order: z.int().positive().max(512),
})
export type PdfLayerReply = Readonly<z.infer<typeof pdfLayerReply>>
