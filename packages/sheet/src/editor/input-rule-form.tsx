import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press, Tick } from '@office/draw/editor'
import type { InputRule } from '../model/sheet-parts.ts'
import { CellsEntry, chosenCells } from './cells-entry.tsx'
import { withSheet } from './command-edits.ts'
import { twoLimits } from './format-draft.ts'
import { inputDraftOf, inputRuleSaid, newInputDraft, type InputDraft } from './input-draft.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setInputRule } from './raw-edits.ts'
import { cellsOfRule, groundOfRule, inputNumber, oneBlock } from './rule-cells.ts'
import { allowNames, compareNames, wrongNames } from './rule-choices.data.ts'

const hints = { wholeNumber: '1 or =B1', number: '0.5 or =B1', date: '31 Dec 2026', time: '9:00', textLength: '10' } as const
function Limits({ draft, onChange }: { readonly draft: InputDraft; readonly onChange: (to: Partial<InputDraft>) => void }): ReactNode {
  const { allow } = draft
  if (allow === 'anything') return <p className="ao-quiet">Write the help below. It shows next to the cell when somebody chooses it</p>
  if (allow === 'checkbox') return <div className="ao-pair">
    <label className="ao-field">Checked<input className="ao-input" value={draft.checked ?? 'Yes'} onChange={(event) => { onChange({ checked: event.currentTarget.value }) }} /></label>
    <label className="ao-field">Unchecked<input className="ao-input" value={draft.unchecked ?? 'No'} onChange={(event) => { onChange({ unchecked: event.currentTarget.value }) }} /></label>
  </div>
  if (allow === 'list') return <><label className="ao-field">Choices, or the cells that hold them<textarea className="ao-input" rows={3} value={draft.choices} placeholder="Yes, No, Maybe" onChange={(event) => { onChange({ choices: event.currentTarget.value }) }} /></label><Tick says="Show an arrow with the choices" on={draft.dropdown} onTurn={(dropdown) => { onChange({ dropdown }) }} /></>
  if (allow === 'formula') return <><Entry says="Formula" value={draft.formula} hint="=COUNTIF($A$2:$A$50,A2)=1" onChange={(formula) => { onChange({ formula }) }} /><p className="ao-quiet">Write it for the first cell. A value is taken when it is true</p></>
  const two = twoLimits(draft.compare)
  return <><Chosen says={allow === 'textLength' ? 'The number of letters is' : 'It is'} value={compareNames.find((c) => c.value === draft.compare)?.value ?? 'between'} options={compareNames} onChoose={(compare) => { onChange({ compare }) }} /><div className={two ? 'ao-pair' : 'ao-stack'}><Entry says={two ? 'From' : 'This'} value={draft.value} hint={hints[allow]} onChange={(value) => { onChange({ value }) }} />{two ? <Entry says="To" value={draft.and} onChange={(and) => { onChange({ and }) }} /> : null}</div></>
}
export function InputRuleForm({ view, initialRule, onDone }: Open & { readonly initialRule: InputRule | undefined; readonly onDone: () => void }): ReactNode {
  const edit = useEditAsOpened(view)
  const [cells, setCells] = useState(() => (initialRule === undefined ? chosenCells(view) : cellsOfRule(view.sheet, initialRule.areas))), [draft, setDraft] = useState<InputDraft>(() => (initialRule === undefined ? newInputDraft : inputDraftOf(groundOfRule(view, initialRule.areas), initialRule))), [asked] = useState(cells), [wrong, setWrong] = useState<string>()
  const change = (to: Partial<InputDraft>): void => { setWrong(undefined); setDraft({ ...draft, ...to }) }
  const save = (): void => {
    const said = inputRuleSaid(draft, groundOfRule(view, []).reading, new Set(view.book.names.map((n) => n.name.toLowerCase()))), number = initialRule === undefined ? undefined : inputNumber(view.sheet, initialRule.id)
    if ('wrong' in said) { setWrong(said.wrong); return }
    if (cells !== asked && cells.includes(',')) { setWrong(oneBlock); return }
    if (initialRule !== undefined && number === undefined) { setWrong('Somebody deleted this rule while you changed it'); return }
    const range = withSheet(view, cells), where = number === undefined ? { range } : { only: { sheet: view.sheet.name, rule: number }, ...(cells === asked ? {} : { range }) }
    if (edit([setInputRule({ ...where, ...said.ok })], number === undefined ? 'Add a rule for typing' : 'Change a rule for typing')) onDone()
  }
  return <><Part title={initialRule === undefined ? 'New rule' : 'Change the rule'}>
    <CellsEntry view={view} says="Cells" value={cells} onChange={(next) => { setWrong(undefined); setCells(next) }} />
    <Chosen says="The cells take" value={draft.allow} options={allowNames} onChoose={(allow) => { change({ allow }) }} />
    <Limits draft={draft} onChange={change} />
    <Tick says="The cell may be empty" on={draft.blankAllowed} onTurn={(blankAllowed) => { change({ blankAllowed }) }} />
  </Part>
  <Part title="Help while typing"><Entry says="Title" value={draft.helpTitle} onChange={(helpTitle) => { change({ helpTitle }) }} /><Entry says="Help" value={draft.helpText} hint="What belongs here" onChange={(helpText) => { change({ helpText }) }} /></Part>
  <Part title="When it does not fit"><Chosen says="Then" value={draft.wrongDo} options={wrongNames} onChoose={(wrongDo) => { change({ wrongDo }) }} />{draft.wrongDo === 'nothing' ? null : <><Entry says="Title" value={draft.wrongTitle} onChange={(wrongTitle) => { change({ wrongTitle }) }} /><Entry says="Message" value={draft.wrongText} hint="We say what the cell takes" onChange={(wrongText) => { change({ wrongText }) }} /></>}
    {wrong === undefined ? null : <p className="ao-wrong" role="alert">{wrong}</p>}
    <div className="ao-panel-buttons"><Press says="Cancel" look="plain" onPress={onDone} /><Press says={initialRule === undefined ? 'Add' : 'Save'} look="main" off={cells.trim() === ''} onPress={save} /></div></Part></>
}
