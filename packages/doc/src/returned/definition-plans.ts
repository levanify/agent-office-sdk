import { Schema } from 'effect'
import { UserText } from '@office/core'
import { child, element, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { finishedParagraph, layeredParagraph } from '../model/paragraph-format.ts'
import { PartPath } from '../model/ids.ts'
import { finishedRun } from '../model/run-format.ts'
import { keptXml, type Step } from '../model/steps.ts'
import type { Style } from '../model/style-sheet.ts'
import { put, setting } from '../model/tree.ts'
import { plainer, plainerParagraph, type Comparison, type Planned } from './comparison.ts'
import { paragraphFields, runFields } from './property-fields.data.ts'
import { propertyChanges, saidBy, sameFields, withChanges, type PropertyChange } from './properties.ts'
import { abstractOf, countingOf, levelsSaid, numOf, styleInWords } from './vocabulary.ts'

interface StyleChange {
  readonly own: Style
  readonly theirs: Style
  readonly paragraph: readonly PropertyChange[]
  readonly run: readonly PropertyChange[]
  readonly based: string | undefined
  readonly table: boolean
}
const tableSaid = (doc: DocReader, s: Style): string =>
  JSON.stringify(
    doc.formatting.sheet
      .table(s.id)
      .map(({ part, table, row, cell, paragraph, run }) => [
        part,
        saidBy(table),
        saidBy(row),
        saidBy(cell),
        paragraph,
        run,
      ]),
  )
function styleChange({ gave, came, words }: Comparison, theirs: Style): StyleChange | undefined {
  const ours = gave.formatting.sheet.style(words.styles.get(theirs.id)),
    a = gave.formatting,
    b = came.formatting
  if (ours === undefined) return undefined
  const before = plainerParagraph(
      finishedParagraph(layeredParagraph(a.sheet.defaults.paragraph, a.styleLayer(ours.id))),
    ),
    after = plainerParagraph(finishedParagraph(layeredParagraph(b.sheet.defaults.paragraph, b.styleLayer(theirs.id)))),
    runBefore = plainer(finishedRun(a.runLayers(undefined, ours.id))),
    runAfter = plainer(finishedRun(b.runLayers(undefined, theirs.id)))
  const looks =
      ours.kind === 'character'
        ? ([
            plainer(finishedRun(a.sheet.layers(ours.id).run)),
            plainer(finishedRun(b.sheet.layers(theirs.id).run)),
          ] as const)
        : ([runBefore, runAfter] as const),
    named = (id: string | undefined): string | undefined => (id === undefined ? undefined : words.styles.get(id))
  const list = (name: string): boolean | undefined =>
    name === 'w:numPr' ? (before.list === undefined) === (after.list === undefined) : undefined
  const paragraph = propertyChanges(child(ours.element, 'w:pPr'), child(theirs.element, 'w:pPr'), list, (name) =>
      sameFields(before, after, paragraphFields.get(name)),
    ),
    run = propertyChanges(
      child(ours.element, 'w:rPr'),
      child(theirs.element, 'w:rPr'),
      () => undefined,
      (name) => sameFields(looks[0], looks[1], runFields.get(name)),
    )
  const standard = ours.basedOn ?? gave.formatting.sheet.standard(ours.kind)?.id,
    based = named(theirs.basedOn) ?? standard,
    table = ours.kind === 'table' && tableSaid(gave, ours) !== tableSaid(came, theirs)
  const moved =
    theirs.basedOn !== undefined &&
    based !== standard &&
    based !== ours.id &&
    (paragraph.length > 0 ||
      run.length > 0 ||
      !sameFields(runBefore, runAfter, ['font', 'size', 'bold', 'italic', 'colour']))
  return paragraph.length + run.length === 0 && !moved && !table
    ? undefined
    : { own: ours, theirs, paragraph, run, based: moved ? based : undefined, table }
}
export function definitionPlans(cmp: Comparison): readonly Planned[] {
  const { mine, gave, came, words } = cmp,
    plans: Planned[] = []
  if (words.newStyles.length + words.newLists.length > 0)
    plans.push({
      about: 'the styles and lists of the new text',
      run: (making) => {
        const counts = new Map(words.counts)
        for (const s of words.newStyles)
          making.slot(
            'styles',
            withAttributes(styleInWords(words, s.element), {
              'w:styleId': words.styles.get(s.id),
              'w:default': undefined,
            }),
          )
        for (const list of words.newLists) {
          const num = numOf(came, list),
            counting = countingOf(came, list),
            abstract = counting === undefined ? undefined : abstractOf(came, counting)
          if (num === undefined || counting === undefined || abstract === undefined) continue
          const known = counts.get(counting),
            id = known ?? making.number()
          if (known === undefined) {
            counts.set(counting, id)
            making.slot(
              'numbering',
              withAttributes(withoutNames(styleInWords(words, abstract)), { 'w:abstractNumId': id }),
            )
          }
          making.slot(
            'numbering',
            withAttributes(put(styleInWords(words, num), setting('w:abstractNumId', id)), {
              'w:numId': words.lists.get(list),
            }),
          )
        }
        return { steps: [], asks: [] }
      },
    })
  for (const theirs of came.formatting.sheet.all) {
    const change = styleChange(cmp, theirs),
      now = change === undefined ? undefined : mine.formatting.sheet.style(change.own.id)
    if (change === undefined || now === undefined) continue
    plans.push({
      about: `the style ${now.name}`,
      run: (making) => {
        const translated = (e: Element): Element => styleInWords(words, e),
          own = making.doc.formatting.sheet.style(now.id)?.element ?? now.element
        if (change.table) {
          making.slot(
            'styles',
            withAttributes(styleInWords(words, change.theirs.element), {
              'w:styleId': now.id,
              'w:default': own.attributes['w:default'],
            }),
          )
          return { steps: [], asks: [] }
        }
        const based = change.based === undefined ? own : put(own, setting('w:basedOn', change.based)),
          settings =
            change.paragraph.length === 0
              ? based
              : put(based, withChanges(child(based, 'w:pPr') ?? element('w:pPr'), change.paragraph, translated))
        making.slot(
          'styles',
          change.run.length === 0
            ? settings
            : put(settings, withChanges(child(settings, 'w:rPr') ?? element('w:rPr'), change.run, translated)),
        )
        return { steps: [], asks: [] }
      },
    })
  }
  const [before, after] = [gave, came].map((d) =>
    JSON.stringify([
      d.formatting.sheet.defaults.paragraph.after,
      d.formatting.sheet.defaults.paragraph.line,
      finishedRun(d.formatting.sheet.defaults.run).font,
      finishedRun(d.formatting.sheet.defaults.run).size,
    ]),
  )
  const looks = [gave, came].map((d) => {
    const s = d.formatting,
      id = s.sheet.standard('paragraph')?.id,
      run = finishedRun(s.runLayers(undefined, id)),
      p = finishedParagraph(layeredParagraph(s.sheet.defaults.paragraph, s.styleLayer(id)))
    return JSON.stringify([run.font, run.size, p.before, p.after, p.line])
  })
  if (before !== after && looks[0] !== looks[1])
    cmp.say('The formatting that all text starts from was changed in Office. That was not taken over')
  const seen = new Set<string>()
  for (const [theirs, ours] of words.lists) {
    const given = [...words.givenLists].find(([, own]) => own === ours)?.[0],
      counting = countingOf(mine, ours),
      abstract = abstractOf(came, countingOf(came, theirs) ?? '')
    if (
      given === undefined ||
      counting === undefined ||
      abstract === undefined ||
      seen.has(counting) ||
      !usedLevelsDiffer(gave, given, came, theirs)
    )
      continue
    seen.add(counting)
    plans.push({
      about: 'how a list is numbered',
      run: (making) => {
        making.slot(
          'numbering',
          withAttributes(withoutNames(styleInWords(words, abstract)), { 'w:abstractNumId': counting }),
        )
        return { steps: [], asks: [] }
      },
    })
  }
  return [...plans, ...themePlans(cmp)]
}
const withoutNames = (abstract: Element): Element =>
  withChildren(
    abstract,
    abstract.children.filter(
      (c) => typeof c === 'string' || !['w:nsid', 'w:tmpl', 'w:styleLink', 'w:numStyleLink', 'w:name'].includes(c.name),
    ),
  )
const usedLevelsDiffer = (a: DocReader, one: string, b: DocReader, other: string): boolean => {
  const levels = new Set([...b.labels.values()].filter((l) => l.list === other).map((l) => l.depth)),
    before = levelsSaid(a, one),
    after = levelsSaid(b, other)
  return [...levels].some((n) => before[n] !== undefined && before[n] !== after[n])
}
function themePlans({ mine, gave, came }: Comparison): readonly Planned[] {
  const told = ({
      formatting: {
        sheet: { theme },
      },
    }: DocReader): string =>
      JSON.stringify([[...theme.colours].sort(([a], [b]) => (a < b ? -1 : 1)), theme.major.latin, theme.minor.latin]),
    path = mine.related('theme'),
    theirs = came.related('theme'),
    tree = theirs === undefined ? undefined : came.tree(theirs),
    part = path === undefined ? undefined : mine.part(path)
  if (path === undefined || part === undefined || tree === undefined || told(gave) === told(came)) return []
  const step: Step = {
    kind: 'part',
    path: Schema.decodeUnknownSync(PartPath)(path),
    part: { type: Schema.decodeUnknownSync(UserText)(part.type), relations: [], xml: keptXml(tree) },
  }
  return [{ about: 'the theme', run: () => ({ steps: [step], asks: [] }) }]
}
