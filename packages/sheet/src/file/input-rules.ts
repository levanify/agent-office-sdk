import { Schema } from 'effect'
import { attribute, child, element, elementsOf, flagAt, localName, textOf, type Element } from '@office/ooxml'
import { checkboxText, looksAlike, type CheckboxValue } from '../model/checkbox-state.ts'
import { InputRule } from '../model/sheet-parts.ts'
import { readEscaped, writeEscaped } from './escaped-text.ts'
import { areasIn, refsOf, type View } from './places.ts'
import { writtenFormula } from './read-formulas.ts'
import { extensions, given, type SheetSource } from './sheet-source.ts'
const readInputRule = Schema.decodeUnknownSync(InputRule)

const boxSpace = 'urn:agent-office:spreadsheet:checkbox'
const typeOf = (value: CheckboxValue): string | undefined =>
  typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'logical' : undefined
function typedChoice(text: string, type: string | undefined): CheckboxValue | undefined {
  if (type === undefined) return text === '' ? undefined : text
  const value = type === 'number' ? Number(text) : type === 'logical' ? text === 'TRUE' : undefined
  return value !== undefined && checkboxText(value) === text && (typeof value === 'boolean' || Number.isFinite(value))
    ? value
    : undefined
}
function checkbox(e: Element) {
  if (attribute(e, 'xmlns:ao') !== boxSpace || attribute(e, 'ao:checkbox') !== '1' || attribute(e, 'type') !== 'list')
    return {}
  const formula = textOf(child(e, 'formula1'))
  if (!formula.startsWith('"') || !formula.endsWith('"') || formula.length > 512) return {}
  const [on = '', off = '', extra] = formula.slice(1, -1).replaceAll('""', '"').split(','),
    checked = typedChoice(on, attribute(e, 'ao:checked')),
    unchecked = typedChoice(off, attribute(e, 'ao:unchecked'))
  return checked === undefined || unchecked === undefined || extra !== undefined || looksAlike({ checked, unchecked })
    ? {}
    : { checkbox: { checked, unchecked } }
}
export function readInputRules(source: SheetSource): readonly InputRule[] {
  const rules = [source.one('dataValidations'), source.extension(extensions.inputRules)].flatMap((list) =>
    list === undefined ? [] : elementsOf(list).filter((e) => localName(e.name) === 'dataValidation'),
  )
  return rules.flatMap((e, i) => {
    const newer = e.name.startsWith('x14:'),
      areas = areasIn(newer ? textOf(child(e, 'xm:sqref')) : attribute(e, 'sqref')),
      first = areas[0]
    if (first === undefined) return []
    const formula = (which: string): unknown => {
      const f = child(e, newer ? `x14:${which}` : which)
      return f === undefined ? undefined : source.formulas.stored(textOf(f), source.sheet, first)
    }
    const said = (name: string): string | undefined => {
      const text = attribute(e, name)
      return text === undefined || text === '' ? undefined : readEscaped(text)
    }
    return [
      readInputRule({
        ...checkbox(e),
        id: `e_${source.number}v${i}`,
        areas,
        kind: attribute(e, 'type') ?? 'none',
        compare: attribute(e, 'operator') ?? 'between',
        ...given('first', formula('formula1')),
        ...given('second', formula('formula2')),
        blankAllowed: flagAt(e, 'allowBlank') ?? false,
        dropdown: !(flagAt(e, 'showDropDown') ?? false),
        strict: attribute(e, 'errorStyle') ?? 'stop',
        ...((flagAt(e, 'showErrorMessage') ?? false) ? {} : { silent: true }),
        ...((flagAt(e, 'showInputMessage') ?? false) ? {} : { promptHidden: true }),
        ...given('errorTitle', said('errorTitle')),
        ...given('errorText', said('error')),
        ...given('promptTitle', said('promptTitle')),
        ...given('promptText', said('prompt')),
      }),
    ]
  })
}
export const inputRulesMeaning = (view: View): unknown =>
  view.sheet.parts.inputRules.map((r) => ({
    ...r,
    id: undefined,
    areas: refsOf(view.sheet, r.areas),
    first: writtenFormula(r.first, view),
    second: writtenFormula(r.second, view),
  }))
export function writeInputRules(view: View): readonly Element[] {
  const rules = view.sheet.parts.inputRules.flatMap((r) => {
    const sqref = refsOf(view.sheet, r.areas),
      formula = (name: string, text: string | undefined): Element | undefined =>
        text === undefined ? undefined : element(name, {}, [text]),
      said = (text: string | undefined): string | undefined => (text === undefined ? undefined : writeEscaped(text))
    return sqref === undefined
      ? []
      : [
          element(
            'dataValidation',
            {
              ...(r.checkbox === undefined
                ? {}
                : {
                    'xmlns:ao': boxSpace,
                    'xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
                    'mc:Ignorable': 'ao',
                    'ao:checkbox': '1',
                    'ao:checked': typeOf(r.checkbox.checked),
                    'ao:unchecked': typeOf(r.checkbox.unchecked),
                  }),
              type: r.kind === 'none' ? undefined : r.kind,
              errorStyle: r.strict === 'stop' ? undefined : r.strict,
              operator: r.compare === 'between' ? undefined : r.compare,
              allowBlank: r.blankAllowed ? true : undefined,
              showDropDown: r.dropdown ? undefined : true,
              showInputMessage: r.promptHidden === true ? undefined : true,
              showErrorMessage: r.silent === true ? undefined : true,
              errorTitle: said(r.errorTitle),
              error: said(r.errorText),
              promptTitle: said(r.promptTitle),
              prompt: said(r.promptText),
              sqref,
            },
            [formula('formula1', writtenFormula(r.first, view)), formula('formula2', writtenFormula(r.second, view))],
          ),
        ]
  })
  return rules.length === 0 ? [] : [element('dataValidations', { count: rules.length }, rules)]
}
