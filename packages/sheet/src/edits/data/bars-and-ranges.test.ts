import { describe, expect, it } from 'vitest'
import {
  again,
  atNine,
  calculated,
  contextOf,
  done,
  openSheet,
  type OpenSheet,
} from '../../changing/on-the-rich-workbook.ts'
import { written } from '../../file/made-file.ts'
import { partIn } from '../../file/made-file.ts'
import { writeBox } from '../../model/address.ts'
import { boxIn } from '../../model/boxes.ts'

const rich = calculated()
const run = (input: Readonly<Record<string, unknown>>): OpenSheet => {
  const file = openSheet(rich)
  done(file.request([{ edit: 'setConditionalFormats', ...input }], contextOf(), atNine))
  return file
}
const rulesOf = (file: OpenSheet) => {
  const sheet = file.reader.sheetNamed('Deals')
  return (sheet?.parts.formatRules ?? []).map((r) => ({
    kind: r.kind,
    bar: r.bar,
    borders: r.style?.borders,
    on: r.areas.flatMap((a) => (sheet === undefined ? [] : (boxIn(sheet, a) ?? []))).map((b) => writeBox(b)),
  }))
}
const bar = {
  when: 'bar',
  colour: '#22C55E',
  solid: true,
  negative: '#DC2626',
  outline: '#166534',
  axis: 'middle',
  fromRight: true,
} as const

describe('data bars with a look of their own', () => {
  it('S14 keeps the flat colour, the colour below zero, the outline and the way of a bar in the file', () => {
    const file = run({ range: 'Deals!B2:D4', rules: [bar] }),
      own = {
        solid: true,
        negative: { rgb: '#DC2626' },
        outline: { rgb: '#166534' },
        axis: 'middle',
        fromRight: true,
      }
    expect(rulesOf(file)[0]?.bar).toEqual(own)
    expect(rulesOf(again(file))[0]?.bar).toEqual(own)
    const { bytes } = written(file.reader),
      xml = [1, 2, 3, 4, 5].map((n) => partIn(bytes, `xl/worksheets/sheet${n}.xml`)).join('')
    expect(xml).toMatch(
      /<x14:dataBar [^>]*border="1"[^>]*gradient="0"[^>]*direction="rightToLeft"[^>]*axisPosition="middle"/,
    )
    expect(xml).toMatch(/<x14:borderColor [^>]*166534"\/><x14:negativeFillColor [^>]*DC2626"\/><x14:axisColor/)
  })
  it('S14 leaves a plain bar as it was', () => {
    expect(rulesOf(run({ range: 'Deals!B2:D4', rules: [{ when: 'bar', colour: '#22C55E' }] }))[0]?.bar).toBeUndefined()
  })
})
describe('one rule over several ranges', () => {
  const look = { fill: '#FFC7CE' }
  it('S14 covers more ranges of the sheet with one rule, and takes the place of the rules in all of them', () => {
    const file = run({ range: 'Deals!C2:C4', rules: [{ when: 'blanks', look }] })
    done(
      file.request(
        [
          {
            edit: 'setConditionalFormats',
            range: 'Deals!B2:B4',
            also: ['Deals!D2:D4', 'Deals!C2:C3'],
            rules: [{ when: 'duplicates', look }],
          },
        ],
        contextOf('u_1', 'm'),
        atNine,
      ),
    )
    expect(rulesOf(file).map(({ kind, on }) => [kind, on])).toEqual([
      ['duplicateValues', ['B2:B4', 'D2:D4', 'C2:C3']],
      ['containsBlanks', ['C4']],
    ])
  })
  it('S14 refuses ranges on two sheets', () => {
    const made = openSheet(rich).request(
      [
        {
          edit: 'setConditionalFormats',
          range: 'Deals!B2:B4',
          also: ['Revenue!B2'],
          rules: [{ when: 'blanks', look }],
        },
      ],
      contextOf(),
      atNine,
    )
    expect('refusal' in made ? made.refusal.message : 'done').toContain('All ranges of a rule are on the same sheet')
  })
})
describe('lines on single sides', () => {
  it('S14 draws only the lines the rule names', () => {
    const file = run({
      range: 'Deals!B2:D4',
      rules: [{ when: 'blanks', look: { border: { left: { kind: 'thin', colour: '#0F172A' }, bottom: 'thin' } } }],
    })
    expect(rulesOf(file)[0]?.borders).toEqual({
      left: { kind: 'thin', colour: { rgb: '#0F172A' } },
      bottom: { kind: 'thin', colour: { auto: true } },
    })
  })
})

describe('rules and formats as other programs write them', () => {
  it('S14 takes the limit of a colour scale from a formula that chooses between cells', () => {
    const file = run({
      range: 'Deals!B2:D4',
      rules: [
        {
          when: 'colourScale',
          stops: [
            { at: { formula: '=IF($G$2="Built-In",2,$G$4)' }, colour: '#FFFFFF' },
            { at: 'max', colour: '#F87171' },
          ],
        },
      ],
    })
    expect(JSON.stringify(rulesOf(again(file)))).toContain('B2:D4')
  })
  it('S14 accepts a number format that starts a new line', () => {
    const file = openSheet(rich)
    done(file.request([{ edit: 'setStyle', range: 'Deals!B2', numberFormat: '0.0\\\n"points"' }], contextOf(), atNine))
    expect(again(file)).toBeDefined()
  })
})
