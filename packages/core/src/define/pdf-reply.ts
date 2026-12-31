import { oneBy } from './one-by.ts'
import { pdfField } from './pdf-field.ts'
import { Schema } from 'effect'
import { giving } from './action.ts'
import { calendarDate, isLocalTime } from './formats.ts'
const imagePosition = giving({
  clip: Schema.optional(
    giving({
      x: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(1)),
      y: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(1)),
      width: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1)),
      height: Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1)),
    }).annotate({ description: 'Visible rectangle as fractions of the full picture from its top left' }),
  ),
  id: Schema.String.check(Schema.isMaxLength(64), Schema.isPattern(/^i_[0-9A-Za-z]+$/)),
  angle: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(360)),
  matrix: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(6, 6)),
})
const storyRange = giving({
  start: Schema.Natural,
  end: Schema.Int.check(Schema.isGreaterThan(0)),
  font: Schema.Literal('Courier'),
  weight: Schema.Literals(['normal', 'bold']),
  color: Schema.String.check(Schema.isPattern(/^#[a-f0-9]{6}$/)),
})
const importedText = giving({
  text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4096)),
  font: Schema.String.check(Schema.isMaxLength(32)),
  size: Schema.Finite.check(Schema.isGreaterThan(0)),
})
const sample = giving({
  x: Schema.Finite,
  y: Schema.Finite,
  pressure: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)),
})
const reviewState = Schema.Literals(['open', 'accepted', 'rejected', 'resolved'])
const reviewEntry = giving({
  id: Schema.String.check(Schema.isMaxLength(96), Schema.isPattern(/^v_[a-zA-Z0-9]+$/)),
  author: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(192)),
  at: Schema.String.check(Schema.isMaxLength(40)).check(isLocalTime),
  before: reviewState,
  state: reviewState,
  reply: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(192))),
})
const area = giving({
  x: Schema.Finite,
  y: Schema.Finite,
  width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
  height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
})
export const pdfReply = giving({
  line: Schema.optional(
    giving({
      text: Schema.String.check(Schema.isMaxLength(20000)),
      box: area,
      font: Schema.String.check(Schema.isMaxLength(256)),
      size: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
      color: Schema.String.check(Schema.isPattern(/^#[0-9A-F]{6}$/)),
      bold: Schema.Boolean,
      italic: Schema.Boolean,
      angle: Schema.Finite,
      paragraph: Schema.String.check(Schema.isMaxLength(20)),
    }).annotate({ description: 'One line of page text with its box in points from the visible top left' }),
  ),
  picture: Schema.optional(
    giving({
      box: area,
      pixels: giving({ width: Schema.Natural, height: Schema.Natural }),
      angle: Schema.Finite,
    }).annotate({ description: 'One picture on the page with its box in points from the visible top left' }),
  ),
  review: Schema.optional(
    giving({
      thread: Schema.String.check(Schema.isPattern(/^t_[ak][1-9][0-9]{0,8}$/)),
      annotation: Schema.String.check(Schema.isPattern(/^[ak]_[1-9][0-9]{0,8}$/)),
      kind: Schema.Literals(['highlight', 'underline', 'strike', 'ink', 'stamp']),
      state: reviewState,
      entries: Schema.Array(reviewEntry).check(Schema.isMaxLength(64)),
    }).annotate({
      description: 'Ordered replies and review decisions from the file. Imported display names do not verify identity.',
    }),
  ),
  annotation: Schema.optional(
    oneBy('kind', [
      giving({
        kind: Schema.Literal('ink'),
        paths: Schema.Array(Schema.Array(sample).check(Schema.isMinLength(2), Schema.isMaxLength(512))).check(
          Schema.isMinLength(1),
          Schema.isMaxLength(16),
        ),
        stroke: giving({
          color: Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/)),
          width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(12)),
        }),
      }),
      giving({
        kind: Schema.Literal('stamp'),
        template: Schema.Literals(['DRAFT', 'PAID', 'RECEIVED']),
        date: calendarDate,
        verified: Schema.Literal(false),
        box: giving({
          x: Schema.Finite,
          y: Schema.Finite,
          width: Schema.Finite.check(Schema.isGreaterThan(0)),
          height: Schema.Finite.check(Schema.isGreaterThan(0)),
        }),
      }),
    ]).annotate({
      description: 'Ink or a visual stamp in displayed page points. A stamp is not a verified signature.',
    }),
  ),
  field: Schema.optional(
    pdfField.annotate({ description: 'One AcroForm field with all visible widgets in original PDF coordinates' }),
  ),
  markup: Schema.optional(
    giving({
      kind: Schema.Literals(['highlight', 'underline', 'strike']),
      color: Schema.String.check(Schema.isPattern(/^#[0-9A-Fa-f]{6}$/)),
      thickness: Schema.optional(
        Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(4)),
      ),
      quads: Schema.Array(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(8, 8))).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(256),
      ),
    }).annotate({ description: 'Text markup over visible glyphs in displayed page points' }),
  ),
  placement: Schema.optional(
    giving({
      clip: Schema.optional(
        giving({
          x: Schema.Natural,
          y: Schema.Natural,
          width: Schema.Int.check(Schema.isGreaterThan(0)),
          height: Schema.Int.check(Schema.isGreaterThan(0)),
        }).annotate({
          description: 'A reversible crop in source pixels from the top left. The full image remains recoverable.',
        }),
      ),
      box: giving({
        x: Schema.Natural,
        y: Schema.Natural,
        width: Schema.Int.check(Schema.isGreaterThan(0)),
        height: Schema.Int.check(Schema.isGreaterThan(0)),
      }),
      pixels: giving({
        width: Schema.Int.check(Schema.isGreaterThan(0)),
        height: Schema.Int.check(Schema.isGreaterThan(0)),
      }),
      angle: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(360)),
    }).annotate({
      description:
        'Managed picture box from the crop top left before page rotation, intrinsic pixel size and clockwise angle',
    }),
  ),
  run: Schema.optional(
    importedText.annotate({ description: 'Visible editable imported text, original font and point size' }),
  ),
  hit: Schema.optional(
    giving({
      runId: Schema.String.check(Schema.isPattern(/^r_[0-9A-Za-z]+$/)),
      page: Schema.Int.check(Schema.isGreaterThan(0)),
      start: Schema.Natural,
      end: Schema.Int.check(Schema.isGreaterThan(0)),
      text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
      font: Schema.String.check(Schema.isMaxLength(32)),
      size: Schema.Finite.check(Schema.isGreaterThan(0)),
      advance: Schema.Finite.check(Schema.isGreaterThan(0)),
      quads: Schema.Array(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(8, 8))).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(256),
      ),
    }).annotate({
      description:
        'Reviewed imported glyphs, offsets, font and width. Apply the complete ordered hit list at this revision.',
    }),
  ),
  story: Schema.optional(
    giving({
      box: giving({
        x: Schema.Natural,
        y: Schema.Natural,
        width: Schema.Int.check(Schema.isGreaterThan(0)),
        height: Schema.Int.check(Schema.isGreaterThan(0)),
      }),
      text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4096)),
      size: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(144)),
      font: Schema.Literal('Courier'),
      fit: Schema.Literals(['strict', 'wrap']),
      styles: Schema.Array(storyRange).check(Schema.isMaxLength(128)),
      lines: Schema.Array(
        giving({
          start: Schema.Natural,
          baseline: Schema.Finite.check(Schema.isGreaterThan(0)),
          width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
        }),
      ).check(Schema.isMinLength(1), Schema.isMaxLength(128)),
    }).annotate({
      description:
        'Editable Courier story with box and baselines measured in points from the visible top left, and end-exclusive ranges',
    }),
  ),
  arrangement: Schema.optional(
    giving({
      bates: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(33))),
      pictures: Schema.optional(
        Schema.Array(Schema.String.check(Schema.isMaxLength(64))).check(Schema.isMaxLength(128)),
      ),
      watermarks: Schema.optional(
        Schema.Array(
          giving({
            all: Schema.Boolean,
            layer: Schema.Literals(['background', 'foreground']),
            asset: Schema.Union([
              giving({ text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(64)) }),
              giving({ image: Schema.String.check(Schema.isMaxLength(64)) }),
            ]),
            opacity: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.01), Schema.isLessThanOrEqualTo(1)),
          }),
        ).check(Schema.isMaxLength(2)),
      ),
      running: Schema.optional(
        giving({
          header: Schema.String.check(Schema.isMaxLength(240)),
          footer: Schema.String.check(Schema.isMaxLength(240)),
          template: giving({
            all: Schema.Boolean,
            header: Schema.String.check(Schema.isMaxLength(120)),
            footer: Schema.String.check(Schema.isMaxLength(120)),
            number: giving({
              start: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(999990000)),
              padding: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(9)),
            }),
          }),
        }).annotate({
          description: 'Resolved running text plus the template for all pages or only pages where it appears',
        }),
      ),
      angle: Schema.Int.check(
        Schema.isGreaterThanOrEqualTo(0),
        Schema.isLessThanOrEqualTo(270),
        Schema.isMultipleOf(90),
      ),
      unit: Schema.Finite.check(Schema.isGreaterThan(0)),
      media: Schema.optional(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(4, 4))),
      crop: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(4, 4)),
      bookmarks: Schema.Array(Schema.Int.check(Schema.isGreaterThan(0))).check(Schema.isMaxLength(512)),
      links: Schema.Array(Schema.String).check(Schema.isMaxLength(4096)),
      destinations: Schema.Array(Schema.String).check(Schema.isMaxLength(4096)),
      fields: Schema.Literals(['none', 'unsupported']),
    }).annotate({
      description:
        'Effective page orientation, PDF crop and user unit, incoming bookmark numbers, annotation IDs and named destinations, and form handling status',
    }),
  ),
  link: Schema.optional(
    giving({
      target: Schema.optional(Schema.Int.check(Schema.isGreaterThan(0))),
      name: Schema.optional(Schema.String.check(Schema.isPattern(/^[A-Za-z][A-Za-z0-9_-]{0,63}$/))),
      url: Schema.optional(Schema.String.check(Schema.isPattern(/^https?:\/\/[!-~]+$/), Schema.isMaxLength(2000))),
      region: giving({ left: Schema.Int, bottom: Schema.Int, right: Schema.Int, top: Schema.Int }),
      bounds: Schema.Array(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0))).check(
        Schema.isBetweenLength(4, 4),
        Schema.makeFilter((values) => (values[2] ?? 0) > 0 && (values[3] ?? 0) > 0),
      ),
    })
      .check(
        Schema.makeFilter((item) =>
          item.url === undefined ? item.target !== undefined : item.target === undefined && item.name === undefined,
        ),
      )
      .annotate({
        description:
          'Page, named or passive web destination and visible left, top, width and height in displayed points',
      }),
  ),
  bookmark: Schema.optional(
    giving({
      title: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
      depth: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(15)),
    }).annotate({ description: 'Bookmark title and zero-based outline depth, in reading order' }),
  ),
  letters: Schema.optional(
    giving({
      text: Schema.String.check(Schema.isMaxLength(20000)),
      start: Schema.Natural,
      y: Schema.Finite,
      height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0)),
      at: Schema.Array(Schema.Finite),
      countsSpaces: Schema.Boolean,
    }).annotate({
      description:
        'One row of selectable letters: the left edge of every character, then the right edge of the last, in points from the visible top left. start is the number of letters before it on the page, with spaces only when countsSpaces is true',
    }),
  ),
  match: Schema.optional(
    giving({
      text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
      quads: Schema.Array(Schema.Array(Schema.Finite).check(Schema.isBetweenLength(8, 8))).check(
        Schema.isMinLength(1),
        Schema.isMaxLength(256),
      ),
    }).annotate({ description: 'Visible matched text and one quadrilateral per glyph in displayed PDF page points' }),
  ),
  images: Schema.optional(
    Schema.Array(imagePosition).check(Schema.isMaxLength(128)).annotate({
      description: 'Managed picture ID, local clockwise angle and unit square to page drawing matrix in painting order',
    }),
  ),
  page: Schema.Int.check(Schema.isGreaterThan(0)),
  width: Schema.Finite.check(Schema.isGreaterThan(0)),
  height: Schema.Finite.check(Schema.isGreaterThan(0)),
  matrix: Schema.Array(Schema.Finite).check(Schema.isBetweenLength(6, 6)),
  warnings: Schema.Array(Schema.String),
})
export type PdfReply = Readonly<typeof pdfReply.Type>

export const pdfLayerReply = giving({
  name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
  view: Schema.Boolean,
  print: Schema.Boolean,
  locked: Schema.Boolean,
  order: Schema.Int.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(512)),
})
export type PdfLayerReply = Readonly<typeof pdfLayerReply.Type>
