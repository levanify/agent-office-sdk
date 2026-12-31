import { withNoteRule } from '../../model/footnote-numbers.ts'
import { taking, byDefault, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, withAttributes, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Hyphenation, planHyphenation } from '../../model/hyphenation.ts'
import { withLineNumbers } from '../../model/line-numbers.ts'
import { Making } from '../../model/making.ts'
import { hasOwnWidths, mirroredMargins, pageShape } from '../../model/measures.ts'
import { PageBorder, withPageBorder } from '../../model/page-frame.ts'
import { sectionAt, sectionStep } from '../../model/section-changes.ts'
import { At } from '../../model/targets.ts'
import { put, setOrDrop, setting, twips } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const noteNumbers = taking({
  format: Schema.Literals(['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter']),
  start: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(3999)),
  restart: Schema.Literals(['continuous', 'eachSect']),
})

const papers: ReadonlyMap<string, readonly [number, number]> = new Map<string, readonly [number, number]>([
  ['A3', [16_838, 23_811]],
  ['A4', [11_906, 16_838]],
  ['A5', [8_391, 11_906]],
  ['Letter', [12_240, 15_840]],
  ['Legal', [12_240, 20_160]],
])
const points = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1_584)),
  starts = {
    'next page': 'nextPage',
    'same page': 'continuous',
    'even page': 'evenPage',
    'odd page': 'oddPage',
  } as const
export const setSection = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setSection',
  says: 'Set paper, margins, binding, borders or columns for a section, or hyphenation for all',
  input: taking({
    section: byDefault(Schema.Union([Schema.Literal('all'), At]), 'all').annotate({
      description: '"all", "section 2" or a place in it',
    }),
    paper: Schema.optional(
      Schema.Union([
        Schema.Literals(['A3', 'A4', 'A5', 'Letter', 'Legal']),
        taking({
          width: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(72), Schema.isLessThanOrEqualTo(1_584)),
          height: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(72), Schema.isLessThanOrEqualTo(1_584)),
        }).annotate({ description: 'Points' }),
      ]),
    ),
    direction: Schema.optional(Schema.Literals(['portrait', 'landscape'])),
    hyphenation: Schema.optional(
      Schema.NullOr(Hyphenation).annotate({
        description: 'All sections. Zone in points. Spell exceptions as hy-phen or unbroken words. Null turns off.',
      }),
    ),
    mirror: Schema.optional(
      Schema.Boolean.annotate({
        description:
          'For section "all" only. Swap the left and right margins on even physical pages throughout the document',
      }),
    ),
    gutter: Schema.optional(
      points.annotate({ description: 'Extra binding space in points, in addition to the margin' }),
    ),
    gutterSide: Schema.optional(Schema.Literals(['left', 'right'])),
    border: Schema.optional(PageBorder),
    margins: Schema.optional(
      taking({
        top: Schema.optional(points),
        bottom: Schema.optional(points),
        left: Schema.optional(points),
        right: Schema.optional(points),
        header: Schema.optional(points),
        footer: Schema.optional(points),
      }).annotate({ description: 'Points' }),
    ),
    footnoteNumbers: Schema.optional(Schema.NullOr(noteNumbers)),
    endnoteNumbers: Schema.optional(
      Schema.NullOr(taking({ ...noteNumbers.fields, placement: Schema.Literals(['section', 'document']) })),
    ),
    lineNumbers: Schema.optional(
      Schema.NullOr(
        taking({
          step: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(32767)).annotate({
            description: 'Draw multiples of this interval',
          }),
          start: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(32767)).annotate({
            description: 'First line number',
          }),
          restart: Schema.Literals(['page', 'section', 'continuous']),
        }),
      ).annotate({ description: 'Number body lines in print layout. Use null to turn off numbering.' }),
    ),
    columns: Schema.optional(
      Schema.Union([
        Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(8)),
        Schema.Array(taking({ width: points, after: Schema.optional(points) })).check(
          Schema.isMinLength(2),
          Schema.isMaxLength(8),
        ),
      ]).annotate({ description: 'A count, or each width in points' }),
    ),
    between: Schema.optional(points.annotate({ description: 'Space between columns, in points' })),
    line: Schema.optional(Schema.Boolean.annotate({ description: 'A line between columns' })),
    starts: Schema.optional(Schema.Literals(['next page', 'same page', 'even page', 'odd page'])),
  }),
  resolve: (doc, input, context) => {
    const one = input.section === 'all' ? undefined : sectionAt(doc, input.section),
      making = new Making(doc, context)
    if (isRefusal(one)) return one
    const change = (properties: Element): Element => {
      const old = child(properties, 'w:pgSz') ?? element('w:pgSz', { 'w:w': 12_240, 'w:h': 15_840 }),
        paper: readonly [number, number] | undefined =
          typeof input.paper === 'string'
            ? (papers.get(input.paper) ?? [11_906, 16_838])
            : input.paper === undefined
              ? undefined
              : [twips(input.paper.width), twips(input.paper.height)]
      let next = withNoteRule(withLineNumbers(properties, input.lineNumbers), input.footnoteNumbers, 'footnote')
      next = withNoteRule(next, input.endnoteNumbers, 'endnote')
      if (input.gutterSide !== undefined)
        next = setOrDrop(next, 'w:rtlGutter', input.gutterSide === 'right' ? true : null)
      if (input.border !== undefined) next = withPageBorder(next, input.border, doc.formatting.sheet.theme)
      if (paper !== undefined || input.direction !== undefined) {
        const now = pageShape(properties),
          [a, b] = paper ?? [twips(now.width), twips(now.height)],
          lying =
            input.direction === undefined
              ? paper === undefined || typeof input.paper === 'string'
                ? now.width > now.height
                : a > b
              : input.direction === 'landscape',
          short = Math.min(a, b),
          long = Math.max(a, b)
        next = put(
          next,
          withAttributes(old, {
            'w:w': lying ? long : short,
            'w:h': lying ? short : long,
            'w:orient': lying ? 'landscape' : undefined,
            'w:code': undefined,
          }),
        )
      }
      if (input.margins !== undefined || input.gutter !== undefined) {
        const { top, bottom, left, right, header, footer } = input.margins ?? {},
          full = {
            'w:top': 1_440,
            'w:right': 1_440,
            'w:bottom': 1_440,
            'w:left': 1_440,
            'w:header': 720,
            'w:footer': 720,
            'w:gutter': 0,
          },
          given = Object.entries({
            'w:top': top,
            'w:right': right,
            'w:bottom': bottom,
            'w:left': left,
            'w:header': header,
            'w:footer': footer,
            'w:gutter': input.gutter,
          }).flatMap(([name, value]) => (value === undefined ? [] : [[name, twips(value)] as const]))
        next = put(next, withAttributes(child(next, 'w:pgMar') ?? element('w:pgMar', full), Object.fromEntries(given)))
      }
      if (input.columns !== undefined || input.between !== undefined || input.line !== undefined) {
        const cols = child(next, 'w:cols') ?? element('w:cols', { 'w:space': 720 }),
          own = typeof input.columns === 'object' ? input.columns : undefined,
          count = typeof input.columns === 'object' ? input.columns.length : input.columns,
          again = input.columns !== undefined || input.between !== undefined
        next = put(next, {
          ...withAttributes(cols, {
            ...(count === undefined ? {} : { 'w:num': count === 1 ? undefined : count }),
            ...(input.between === undefined ? {} : { 'w:space': twips(input.between) }),
            ...(input.line === undefined ? {} : { 'w:sep': input.line ? '1' : undefined }),
            ...(again ? { 'w:equalWidth': own === undefined ? undefined : '0' } : {}),
          }),
          children:
            own?.map(({ width, after }, i) =>
              element('w:col', {
                'w:w': twips(width),
                'w:space': i + 1 === own.length ? undefined : twips(after ?? 0),
              }),
            ) ?? (again ? [] : cols.children),
        })
      }
      return input.starts === undefined
        ? next
        : input.starts === 'next page'
          ? setOrDrop(next, 'w:type', null)
          : put(next, setting('w:type', starts[input.starts]))
    }
    if (typeof input.columns === 'object' && input.between !== undefined)
      return refuse('invalid', 'Give the space after each column, or one count with the space between')
    const all = one === undefined ? doc.sections : [one]
    for (const s of all) {
      const cols = child(s.properties, 'w:cols')
      if (input.between !== undefined && input.columns === undefined && hasOwnWidths(cols))
        return refuse('invalid', 'Set a column count to replace fixed widths with equally spaced columns')
      const shape = pageShape(change(s.properties)),
        wide = shape.width - shape.left - shape.right,
        tall = shape.height - Math.abs(shape.top) - Math.abs(shape.bottom)
      const required = shape.columns.reduce(
        (sum, c, i) => sum + c.width + (i + 1 === shape.columns.length ? 0 : c.after),
        0,
      )
      if (twips(required) > twips(wide))
        return refuse('invalid', `The columns in section ${s.number} do not fit between the margins`)
      if (wide < 36 || tall < 36 || shape.columns.some((c) => c.width < 24))
        return refuse(
          'invalid',
          `The margins and columns leave no room for text in section ${s.number}: ${Math.round(wide)} by ${Math.round(tall)} points`,
        )
    }
    if (input.hyphenation !== undefined) {
      if (one !== undefined)
        return refuse('invalid', 'Automatic hyphenation applies to the entire document. Use section "all"')
      const failure = planHyphenation(doc, making, input.hyphenation)
      if (failure !== undefined) return failure
    }
    if (input.endnoteNumbers?.placement === 'section' && doc.related('settings') === undefined)
      making.slot('settings', element('w:endnotePr', {}, [setting('w:pos', 'sectEnd')]))
    if (input.mirror !== undefined) {
      if (one !== undefined)
        return refuse('invalid', 'Mirrored margins apply to the entire document. Use section "all"')
      if (input.mirror !== mirroredMargins(doc)) making.slot('settings', setting('w:mirrorMargins', input.mirror))
    }
    return making.steps(all.flatMap((s) => sectionStep(doc, making, s, change)))
  },
  example: { section: 'all', paper: 'A4', direction: 'landscape', margins: { left: 54, right: 54 } },
})
