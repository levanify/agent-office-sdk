import type { ReactNode } from 'react'
import { Colours, Press, usePart } from '@office/draw/editor'
import { ListLevels } from './list-levels.tsx'
import { Amount, Chosen, Part, Tick, type Open } from './panel-fields.tsx'
import { inkFor } from './style-names.ts'
import { TabStopsPart } from './tab-stops-part.tsx'

const lines = [
  ['lineAbove', 'Line above'],
  ['lineBelow', 'Line below'],
  ['lineLeft', 'Left border'],
  ['lineRight', 'Right border'],
  ['lineBetween', 'Line between'],
] as const
const sides = [
  { value: 'left', says: 'Left' },
  { value: 'centre', says: 'Centre' },
  { value: 'right', says: 'Right' },
  { value: 'justified', says: 'Justified' },
  { value: 'distributed', says: 'Spread out' },
] as const
const spacings = [
    { value: 'times', says: 'Times a line' },
    { value: 'points', says: 'Exactly, in points' },
  ] as const,
  firsts = [
    { value: 'none', says: 'Like the others' },
    { value: 'in', says: 'Further in' },
    { value: 'out', says: 'Further out' },
  ] as const
export function ParagraphPanel({ view }: Open): ReactNode {
  const { paragraph: p, canEdit, text } = usePart(view.followers, 'state', () => view.lookShown),
    facts = usePart(view.followers, 'state', () => view.styles),
    off = !canEdit,
    set = (style: Readonly<Record<string, unknown>>, says: string): void => {
      view.restyleParagraphs(style, says)
    },
    first = p.firstLine === 0 ? 'none' : p.firstLine > 0 ? 'in' : 'out',
    lined = typeof p.line === 'number' ? 'times' : 'points',
    amount = typeof p.line === 'number' ? p.line : p.line.points
  return (
    <>
      <ListLevels view={view} />
      <Part title="Where the text stands">
        <Chosen
          says="Alignment"
          value={p.align}
          options={sides}
          off={off}
          onChoose={(align) => {
            set({ align }, 'Align text')
          }}
        />
        <div className="ao-pair">
          <Amount
            says="Indent"
            value={p.indent}
            unit="pt"
            off={off}
            least={0}
            most={600}
            onDone={(indent) => {
              set({ indent }, 'Indent')
            }}
          />
          <Chosen
            says="First line"
            value={first}
            options={firsts}
            off={off}
            onChoose={(how) => {
              set(
                how === 'none'
                  ? { firstLine: 0 }
                  : how === 'in'
                    ? { firstLine: 18 }
                    : { hanging: 18, indent: Math.max(18, view.look.paragraph.indent) },
                'First line',
              )
            }}
          />
        </div>
        {first === 'none' ? null : (
          <Amount
            says={first === 'in' ? 'First line further in by' : 'First line further out by'}
            value={Math.abs(p.firstLine)}
            unit="pt"
            off={off}
            least={0}
            most={400}
            onDone={(by) => {
              set(first === 'in' ? { firstLine: by } : { hanging: by }, 'First line')
            }}
          />
        )}
        <Tick
          says="Right to left"
          on={p.rightToLeft}
          off={off}
          onTurn={(rightToLeft) => {
            set({ rightToLeft }, 'Direction of the text')
          }}
        />
      </Part>
      <Part title="Space">
        <div className="ao-pair">
          <Amount
            says="Before"
            value={p.before}
            unit="pt"
            off={off}
            least={0}
            most={600}
            onDone={(spaceBefore) => {
              set({ spaceBefore }, 'Space before')
            }}
          />
          <Amount
            says="After"
            value={p.after}
            unit="pt"
            off={off}
            least={0}
            most={600}
            onDone={(spaceAfter) => {
              set({ spaceAfter }, 'Space after')
            }}
          />
        </div>
        <div className="ao-pair">
          <Chosen
            says="Lines"
            value={lined}
            options={spacings}
            off={off}
            onChoose={(how) => {
              set({ lineSpacing: how === 'times' ? 1.15 : { points: Math.round(text.size * 1.2) } }, 'Line spacing')
            }}
          />
          <Amount
            says={lined === 'times' ? 'Times' : 'Height'}
            value={amount}
            {...(lined === 'times' ? {} : { unit: 'pt' })}
            off={off}
            least={lined === 'times' ? 0.5 : 1}
            most={lined === 'times' ? 10 : 400}
            onDone={(n) => {
              set({ lineSpacing: lined === 'times' ? n : { points: n } }, 'Line spacing')
            }}
          />
        </div>
      </Part>
      <TabStopsPart view={view} />
      <Part title="Over pages">
        <Tick
          says="Prevent single lines at page breaks"
          on={p.widows}
          off={off}
          onTurn={(widowControl) => {
            set({ widowControl }, 'Widow and orphan control')
          }}
        />
        <Tick
          says="Keep with the next paragraph"
          on={p.keepNext}
          off={off}
          onTurn={(keepWithNext) => {
            set({ keepWithNext }, 'Keep with the next paragraph')
          }}
        />
        <Tick
          says="Keep its lines together"
          on={p.keepLines}
          off={off}
          onTurn={(keepLinesTogether) => {
            set({ keepLinesTogether }, 'Keep lines together')
          }}
        />
        <Tick
          says="Begin on a new page"
          on={p.newPage}
          off={off}
          onTurn={(startOnNewPage) => {
            set({ startOnNewPage }, 'Begin on a new page')
          }}
        />
      </Part>
      <Part title="Background and lines">
        <div className="ao-row">
          <span>Background</span>
          <Colours
            says="Background of the paragraph"
            icon="fill"
            value={p.fill}
            none="None"
            off={off}
            theme={facts.swatches}
            onChoose={(colour) => {
              set({ fill: colour === null ? null : inkFor(facts, colour) }, 'Background')
            }}
          />
        </div>
        <div className="ao-sides">
          {lines.map(([field, says]) => (
            <Press
              key={field}
              says={says}
              look="plain"
              off={off}
              onPress={() => {
                set({ [field]: { width: 0.75 } }, says)
              }}
            />
          ))}
          <Press
            says="No lines"
            look="plain"
            off={off}
            onPress={() => {
              set(Object.fromEntries(lines.map(([field]) => [field, 'none'])), 'No lines')
            }}
          />
        </div>
      </Part>
      <Part title="Letters">
        <Amount
          says="Space between letters"
          value={text.spacing}
          unit="pt"
          off={off}
          least={-20}
          most={50}
          onDone={(spacing) => {
            view.writing.restyle({ spacing }, { spacing }, 'Space between letters')
          }}
        />
      </Part>
    </>
  )
}
