import type { InputRule } from '../model/sheet-parts.ts'
import { readSpot } from '../model/address.ts'
import { formulaSaid, limitSaid, shownFormula, shownLimit, type RuleGround, type Said } from './rule-limits.ts'
import { twoLimits } from './format-draft.ts'
import { readTyped, textForTyping, type Reading } from '../changing/typed-text.ts'
import { actsWhenWrong, allows } from '../model/input-rule-words.ts'
import type { CheckboxValue } from '../model/checkbox-state.ts'

export type Allow =
  'checkbox' | 'list' | 'wholeNumber' | 'number' | 'date' | 'time' | 'textLength' | 'formula' | 'anything'
export type WhenWrongDo = 'stop' | 'warn' | 'mention' | 'nothing'
export interface InputDraft {
  readonly checked?: string
  readonly unchecked?: string
  readonly allow: Allow
  readonly choices: string
  readonly dropdown: boolean
  readonly compare: string
  readonly value: string
  readonly and: string
  readonly formula: string
  readonly blankAllowed: boolean
  readonly helpTitle: string
  readonly helpText: string
  readonly wrongDo: WhenWrongDo
  readonly wrongTitle: string
  readonly wrongText: string
}
export const newInputDraft: Readonly<InputDraft> = {
  allow: 'list',
  choices: '',
  dropdown: true,
  compare: 'between',
  value: '',
  and: '',
  formula: '',
  blankAllowed: true,
  helpTitle: '',
  helpText: '',
  wrongDo: 'stop',
  wrongTitle: '',
  wrongText: '',
}
export function inputDraftOf(ground: RuleGround, rule: InputRule): InputDraft {
  const format = rule.kind === 'date' ? 'd mmm yyyy' : rule.kind === 'time' ? 'h:mm' : 'General',
    choices = rule.kind === 'list' ? shownLimit(ground, rule.first) : ''
  return {
    ...(rule.checkbox === undefined
      ? {}
      : {
          checked: textForTyping(rule.checkbox.checked, false, ground.reading),
          unchecked: textForTyping(rule.checkbox.unchecked, false, ground.reading),
        }),
    allow: rule.checkbox === undefined ? allows[rule.kind] : 'checkbox',
    choices: choices.startsWith('=') ? choices.slice(1) : choices,
    dropdown: rule.dropdown,
    compare: rule.compare,
    value: rule.kind === 'list' || rule.kind === 'custom' ? '' : shownLimit(ground, rule.first, format),
    and: shownLimit(ground, rule.second, format),
    formula: rule.kind === 'custom' ? shownFormula(ground, rule.first) : '',
    blankAllowed: rule.blankAllowed,
    helpTitle: rule.promptTitle ?? '',
    helpText: rule.promptText ?? '',
    wrongDo: rule.silent === true ? 'nothing' : actsWhenWrong[rule.strict],
    wrongTitle: rule.errorTitle ?? '',
    wrongText: rule.errorText ?? '',
  }
}
const isPlace = (text: string, names: ReadonlySet<string>): boolean =>
  text.startsWith('=') || readSpot(text.replaceAll('$', '')) !== undefined || names.has(text.toLowerCase())
function choicesSaid(text: string, names: ReadonlySet<string>): Said<string | readonly string[]> {
  const said = text.trim(),
    list = said
      .split(/[,\n]/)
      .map((c) => c.trim())
      .filter((c) => c !== '')
  if (said === '') return { wrong: 'Write the choices with commas between them, or the cells that hold them' }
  return isPlace(said, names) || /^[^(]*\(.*\)$/.test(said) ? { ok: said } : { ok: list }
}
function checkboxSaid(typed: string, reading: Reading): CheckboxValue | undefined {
  const text = typed.trim(),
    { value, format } = readTyped(text, { ...reading, format: 'General' })
  if (value === null) return undefined
  if (format !== undefined) return text
  if (typeof value !== 'object') return value
  const said = value.text.trim()
  return said === '' ? undefined : said
}
function allowedSaid(
  draft: InputDraft,
  reading: Reading,
  names: ReadonlySet<string>,
): Said<Readonly<Record<string, unknown>>> {
  const { allow } = draft
  if (allow === 'anything') return { ok: { allow } }
  if (allow === 'checkbox') {
    const checked = checkboxSaid(draft.checked ?? 'Yes', reading),
      unchecked = checkboxSaid(draft.unchecked ?? 'No', reading)
    return checked === undefined || unchecked === undefined
      ? { wrong: 'Write a value for checked and one for unchecked' }
      : { ok: { allow, checked, unchecked } }
  }
  if (allow === 'list') {
    const said = choicesSaid(draft.choices, names)
    return 'wrong' in said ? said : { ok: { allow, from: said.ok, dropdown: draft.dropdown } }
  }
  if (allow === 'formula') {
    const said = formulaSaid(draft.formula)
    return 'wrong' in said ? said : { ok: { allow, formula: said.ok } }
  }
  const first = limitSaid(draft.value, reading, true),
    second = twoLimits(draft.compare) ? limitSaid(draft.and, reading, true) : undefined
  if ('wrong' in first) return first
  if (second !== undefined && 'wrong' in second) return second
  return { ok: { allow, is: draft.compare, value: first.ok, ...(second === undefined ? {} : { and: second.ok }) } }
}
export function inputRuleSaid(
  draft: InputDraft,
  reading: Reading,
  names: ReadonlySet<string>,
): Said<Readonly<Record<string, unknown>>> {
  const allowed = allowedSaid(draft, reading, names),
    helpTitle = draft.helpTitle.trim(),
    helpText = draft.helpText.trim(),
    title = draft.wrongTitle.trim(),
    text = draft.wrongText.trim()
  if ('wrong' in allowed) return allowed
  if (helpText === '' && helpTitle !== '') return { wrong: 'Write the help itself under its title' }
  return {
    ok: {
      rule: allowed.ok,
      blankAllowed: draft.blankAllowed,
      ...(helpText === '' ? {} : { help: { text: helpText, ...(helpTitle === '' ? {} : { title: helpTitle }) } }),
      whenWrong: { do: draft.wrongDo, ...(title === '' ? {} : { title }), ...(text === '' ? {} : { text }) },
    },
  }
}
