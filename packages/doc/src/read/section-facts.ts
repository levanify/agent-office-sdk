import type { DocReader } from '../model/doc.ts'
import type { Section } from '../model/flow.ts'
import { bindingOf, mirroredMargins, pageShape } from '../model/measures.ts'
import {
  edgeKinds,
  edgePath,
  evenPages,
  hasEdge,
  pageNumbering,
  type EdgeKind,
  type EdgePages,
} from '../model/section-changes.ts'
import { switchOf, valueOf } from '../model/tree.ts'

const starts = {
  nextPage: 'next page',
  continuous: 'same page',
  evenPage: 'even page',
  oddPage: 'odd page',
  nextColumn: 'next column',
} as const
const rounded = (points: number): number => Math.round(points * 100) / 100

export interface RunningHead {
  readonly kind: EdgeKind
  readonly pages: 'others' | 'first' | 'even'
  readonly text: string
  readonly inherited: boolean
}
function runningHeads(doc: DocReader, section: Section): readonly RunningHead[] {
  const shown: readonly EdgePages[] = [
    'default',
    ...(switchOf(section.properties, 'w:titlePg') === true ? (['first'] as const) : []),
    ...(evenPages(doc) ? (['even'] as const) : []),
  ]
  return edgeKinds.flatMap((kind) =>
    shown.flatMap((pages): readonly RunningHead[] => {
      const path = edgePath(doc, section, kind, pages),
        story = path === undefined ? undefined : doc.story(path)
      if (story === undefined) return []
      const text = story.blocks
        .flatMap((block) => doc.paragraphsOf(block))
        .map((p) => doc.inline(p).text.replaceAll('\uFFFC', ''))
        .join('\n')
      return [
        {
          kind,
          pages: pages === 'default' ? 'others' : pages,
          text,
          inherited: !hasEdge(section.properties, kind, pages),
        },
      ]
    }),
  )
}

export function sectionFacts(doc: DocReader, section: Section) {
  const { properties, number } = section,
    shape = pageShape(properties),
    binding = bindingOf(properties),
    type = valueOf(properties, 'w:type')
  return {
    number,
    paper: { width: shape.width, height: shape.height },
    direction: shape.width > shape.height ? 'landscape' : 'portrait',
    margins: {
      top: shape.top,
      bottom: shape.bottom,
      left: binding.left,
      right: binding.right,
      header: shape.header,
      footer: shape.footer,
    },
    gutter: binding.gutter,
    gutterSide: binding.gutterSide,
    mirrored: mirroredMargins(doc),
    columns: shape.columns.map(({ width, after }) => ({ width: rounded(width), after: rounded(after) })),
    columnLine: shape.line,
    starts: Object.entries(starts).find(([name]) => name === type)?.[1] ?? 'next page',
    pageNumbers: pageNumbering(properties),
    runningHeads: runningHeads(doc, section),
  }
}
export type SectionFacts = ReturnType<typeof sectionFacts>
