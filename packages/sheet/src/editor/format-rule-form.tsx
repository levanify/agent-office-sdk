import { useState, type ReactNode } from 'react'
import { Chosen, Colours, Entry, Part, Press, Tick, usePartOfFile, useRead } from '@office/draw/editor'
import type { FormatRule } from '../model/sheet-parts.ts'
import { CellsEntry, chosenCells } from './cells-entry.tsx'
import { withSheet } from './command-edits.ts'
import { draftOf, hasLook, newDraft, ruleSaid, startStops, twoLimits, type FormatDraft, type StopDraft, type When } from './format-draft.ts'
import { IconSet } from './icon-set.tsx'
import { LookPart } from './look-part.tsx'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setConditionalFormats } from './raw-edits.ts'
import { averageNames, compareNames, endNames, iconSetNames, periodNames, ruleKinds, scalePresets, textNames } from './rule-choices.data.ts'
import { cellsOfRule, formatNumber, groundOfRule, oneBlock } from './rule-cells.ts'
import { inkSaid, inkShown } from './rule-ink.ts'

interface Drafting extends Open { readonly draft: FormatDraft; readonly onChange: (to: Partial<FormatDraft>) => void }
function Stops({ view, draft, onChange }: Drafting): ReactNode {
  const theme = usePartOfFile(view.host, (file) => file.reader.theme.colours), shown = useRead(view.host, () => draft.stops.map((s) => inkShown(view, s.colour))), { when } = draft, last = draft.stops.length - 1
  const set = (at: number, to: Partial<StopDraft>): void => { onChange({ stops: draft.stops.map((s, i) => (i === at ? { ...s, ...to } : s)) }) }
  const names = when === 'icons' ? draft.stops.map((_, i) => (i === 0 ? 'The lowest icon from' : `Icon ${i + 1} from`)) : when === 'bar' ? ['The shortest bar', 'The longest bar'] : draft.stops.map((_, i) => (i === 0 ? 'Begins with' : i === last ? 'Ends with' : 'In the middle'))
  return <>{draft.stops.map((stop, i) => (when === 'icons' && i === 0 ? null : <div key={`${i + 1}`} className="ao-stop"><Chosen says={names[i] ?? ''} value={stop.at} options={endNames.filter((e) => when !== 'icons' || e.value !== 'min' && e.value !== 'max')} onChoose={(at) => { set(i, { at }) }} />{stop.at === 'min' || stop.at === 'max' ? null : <Entry says={stop.at === 'formula' ? 'Formula' : 'Value'} value={stop.value} hint={stop.at === 'formula' ? '=$B$1' : '50'} onChange={(value) => { set(i, { value }) }} />}{when === 'colourScale' ? <Colours says={`Colour ${i + 1}`} icon="fill" value={shown[i]} theme={theme} onChoose={(hex) => { if (hex !== null) set(i, { colour: inkSaid(view.book, hex) }) }} /> : null}</div>))}</>
}
function Scale({ view, draft, onChange }: Drafting): ReactNode {
  return <><div className="ao-look-presets">{scalePresets.map(({ says, colours }) => <button key={says} type="button" className="ao-look-preset" aria-label={says} title={says} style={{ background: `linear-gradient(to right, ${colours.join(', ')})` }} onClick={() => { const ends = startStops('colourScale', ''), stops = colours.length === 2 ? [ends[0], ends[2]] : ends; onChange({ stops: stops.flatMap((s, i) => { const colour = colours[i]; return s === undefined || colour === undefined ? [] : [{ ...s, colour }] }) }) }} />)}</div>
    <Stops view={view} draft={draft} onChange={onChange} /></>
}
function Bar({ view, draft, onChange }: Drafting): ReactNode {
  const theme = usePartOfFile(view.host, (file) => file.reader.theme.colours), [first] = draft.stops, colour = useRead(view.host, () => inkShown(view, first?.colour))
  return <><div className="ao-row"><span>Colour of the bars</span><Colours says="Colour of the bars" icon="fill" value={colour} theme={theme} onChoose={(hex) => { if (hex !== null) onChange({ stops: draft.stops.map((s) => ({ ...s, colour: inkSaid(view.book, hex) })) }) }} /></div>
    <Stops view={view} draft={draft} onChange={onChange} /><Tick says="Show the number too" on={draft.valueShown} onTurn={(valueShown) => { onChange({ valueShown }) }} /></>
}
function Icons({ view, draft, onChange }: Drafting): ReactNode {
  const name = iconSetNames.find((n) => n.value === draft.icons)?.value ?? '3TrafficLights1'
  return <><Chosen says="Icons" value={name} options={iconSetNames} onChoose={(icons) => { onChange({ icons, ...(icons.slice(0, 1) === draft.icons.slice(0, 1) ? {} : { stops: startStops('icons', icons) }) }) }} /><IconSet name={name} reversed={draft.reversed} />
    <Stops view={view} draft={draft} onChange={onChange} /><Tick says="The other way round" on={draft.reversed} onTurn={(reversed) => { onChange({ reversed }) }} /><Tick says="Show the number too" on={draft.valueShown} onTurn={(valueShown) => { onChange({ valueShown }) }} /></>
}
function About({ view, draft, onChange }: Drafting): ReactNode {
  switch (draft.when) {
    case 'value': return <><Chosen says="The value is" value={compareNames.find((c) => c.value === draft.compare)?.value ?? 'equal'} options={compareNames} onChoose={(compare) => { onChange({ compare }) }} /><div className={twoLimits(draft.compare) ? 'ao-pair' : 'ao-stack'}><Entry says={twoLimits(draft.compare) ? 'From' : 'This'} value={draft.value} hint="1,000 or =B1" onChange={(value) => { onChange({ value }) }} />{twoLimits(draft.compare) ? <Entry says="To" value={draft.and} onChange={(and) => { onChange({ and }) }} /> : null}</div></>
    case 'text': return <><Chosen says="The text" value={textNames.find((c) => c.value === draft.textIs)?.value ?? 'contains'} options={textNames} onChoose={(textIs) => { onChange({ textIs }) }} /><Entry says="This" value={draft.text} onChange={(text) => { onChange({ text }) }} /></>
    case 'date': return <Chosen says="The date is" value={periodNames.find((c) => c.value === draft.period)?.value ?? 'today'} options={periodNames} onChoose={(period) => { onChange({ period }) }} />
    case 'highest': case 'lowest': return <><Entry says={draft.percent ? 'Share of the cells, in percent' : 'How many cells'} value={draft.count} onChange={(count) => { onChange({ count }) }} /><Tick says="Percent" on={draft.percent} onTurn={(percent) => { onChange({ percent }) }} /></>
    case 'average': return <div className="ao-pair"><Chosen says="The average" value={draft.average} options={averageNames} onChoose={(average) => { onChange({ average }) }} /><Entry says="Standard deviations" value={draft.deviations} hint="None" onChange={(deviations) => { onChange({ deviations }) }} /></div>
    case 'formula': return <><Entry says="Formula" value={draft.formula} hint="=$B3>$B$7" onChange={(formula) => { onChange({ formula }) }} /><p className="ao-quiet">Write it for the first cell. It moves along for the others, as a copied formula does</p></>
    case 'colourScale': return <Scale view={view} draft={draft} onChange={onChange} />
    case 'bar': return <Bar view={view} draft={draft} onChange={onChange} />
    case 'icons': return <Icons view={view} draft={draft} onChange={onChange} />
    case 'duplicates': case 'unique': case 'blanks': case 'notBlanks': case 'errors': case 'noErrors': return null
  }
}
export function FormatRuleForm({ view, initialRule, onDone }: Open & { readonly initialRule: FormatRule | undefined; readonly onDone: () => void }): ReactNode {
  const edit = useEditAsOpened(view)
  const [cells, setCells] = useState(() => (initialRule === undefined ? chosenCells(view) : cellsOfRule(view.sheet, initialRule.areas))), [draft, setDraft] = useState<FormatDraft>(() => (initialRule === undefined ? newDraft : draftOf(groundOfRule(view, initialRule.areas), initialRule))), [asked] = useState(cells), [wrong, setWrong] = useState<string>()
  const change = (to: Partial<FormatDraft>): void => { setWrong(undefined); setDraft({ ...draft, ...to }) }, kind = (when: When): void => { change({ when, stops: startStops(when, draft.icons) }) }
  const save = (): void => {
    const said = ruleSaid(draft, groundOfRule(view, []).reading), number = initialRule === undefined ? undefined : formatNumber(view.sheet, initialRule.id)
    if ('wrong' in said) { setWrong(said.wrong); return }
    if (cells !== asked && cells.includes(',')) { setWrong(oneBlock); return }
    if (initialRule !== undefined && number === undefined) { setWrong('Somebody deleted this rule while you changed it'); return }
    const range = withSheet(view, cells), rules = number === undefined ? { range, rules: [said.ok], keepOthers: true } : { only: { sheet: view.sheet.name, rule: number }, rules: [said.ok], ...(cells === asked ? {} : { range }) }
    if (edit([setConditionalFormats(rules)], number === undefined ? 'Add a conditional format' : 'Change a conditional format')) onDone()
  }
  return <Part title={initialRule === undefined ? 'New rule' : 'Change the rule'}>
    <CellsEntry view={view} says="Cells" value={cells} onChange={(next) => { setWrong(undefined); setCells(next) }} />
    <Chosen says="Change the look of" value={draft.when} options={ruleKinds} onChoose={kind} />
    <About view={view} draft={draft} onChange={change} />
    {hasLook(draft.when) ? <><LookPart view={view} draft={draft} onChange={(look) => { change({ look, lookTouched: true }) }} /><Tick says="Stop here: skip the rules below" on={draft.stop} onTurn={(stop) => { change({ stop }) }} /></> : null}
    {initialRule?.kept === undefined ? null : <p className="ao-quiet">This rule has details of Excel that we keep but cannot show, such as the colour of negative bars. They go when you save</p>}
    {wrong === undefined ? null : <p className="ao-wrong" role="alert">{wrong}</p>}
    <div className="ao-panel-buttons"><Press says="Cancel" look="plain" onPress={onDone} /><Press says={initialRule === undefined ? 'Add' : 'Save'} look="main" off={cells.trim() === ''} onPress={save} /></div>
  </Part>
}
