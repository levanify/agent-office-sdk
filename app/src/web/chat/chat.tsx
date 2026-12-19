import { useState, type KeyboardEvent, type ReactNode, type SubmitEvent } from 'react'
import { ArtifactCard, useOffice, useOfficeNow, type Selection } from '@office/react'
import { ask, type AgentSays, type Message, type TouchedFile } from './agent-says.ts'

type Undone = 'no' | 'now' | 'yes' | 'to_decide'
interface Turn { readonly id: number; readonly asked: string; readonly about: string | undefined; readonly said: readonly string[]; readonly files: readonly TouchedFile[]; readonly request: string | undefined; readonly works: boolean; readonly stopped: string | undefined; readonly undone: Undone }
const ideas: readonly string[] = ['Build the budget', 'Raise what I selected by 10%', 'What does the budget say?']

const prompts: readonly string[] = ['Make a monthly budget spreadsheet with sample costs and totals', 'Create a 4-slide deck on opening a coffee shop', 'Write a one-page project kickoff brief']
const historyOf = (turns: readonly Turn[]): readonly Message[] => turns.slice(-6).flatMap((turn): Message[] => {
  const reply = [...turn.said, ...turn.files.map((file) => `Created ${file.type} “${file.title}”`)].join('\n')
  return turn.stopped === undefined && reply !== '' ? [{ role: 'user', content: turn.asked.slice(0, 4000) }, { role: 'assistant', content: reply.slice(0, 4000) }] : []
})

function heard(turn: Turn, says: AgentSays): Turn {
  if (says.kind === 'error') return { ...turn, stopped: says.text }
  if (says.kind === 'request') return { ...turn, request: says.request }
  if (says.kind === 'text') return { ...turn, said: [...turn.said, says.text] }
  return { ...turn, files: [...turn.files.filter((file) => file.id !== says.id), says] }
}
const wordsOf = (error: unknown): string => (error instanceof Error ? error.message : 'Something went wrong')
export function Chat({ model }: { readonly model: string | undefined }): ReactNode {
  const office = useOffice(), now = useOfficeNow(), [turns, setTurns] = useState<readonly Turn[]>([]), [text, setText] = useState(''), [without, setWithout] = useState<string | undefined>(undefined)
  const place = now.place === without || (model !== undefined && !/^raise what i selected/i.test(text.trim())) ? undefined : now.place, works = turns.some((turn) => turn.works)
  const change = (id: number, to: (turn: Turn) => Turn): void => { setTurns((all) => all.map((turn) => (turn.id === id ? to(turn) : turn))) }
  const answer = async (id: number, asked: string, selection: Selection | undefined): Promise<void> => {
    for await (const says of ask(asked, selection, model === undefined ? undefined : historyOf(turns))) {
      change(id, (turn) => heard(turn, says))
      if (says.kind === 'file') office.offer(says.id, says.place)
    }
  }
  const send = (asked: string): void => {
    if (asked.trim() === '' || works) return
    const id = turns.length, selection = place === undefined ? undefined : now.selection()
    setTurns([...turns, { id, asked, about: selection?.place, said: [], files: [], request: undefined, works: true, stopped: undefined, undone: 'no' }])
    setText('')
    const end = (stopped: string | undefined): void => { change(id, (turn) => ({ ...turn, works: false, stopped: stopped ?? turn.stopped })) }, report = (error: unknown): void => { end(wordsOf(error)) }
    answer(id, asked, selection).then(() => { end(undefined) }, report)
  }
  const undo = ({ id, request }: Turn): void => {
    if (request === undefined) return
    change(id, (turn) => ({ ...turn, undone: 'now' }))
    const report = (error: unknown): void => { change(id, (turn) => ({ ...turn, undone: 'no', said: [...turn.said, `It was not undone. ${wordsOf(error)}`] })) }
    office.takeBack(request).then((done) => { change(id, (turn) => ({ ...turn, undone: done === 'done' ? 'yes' : done === 'left' ? 'no' : 'to_decide' })) }, report)
  }
  const submit = (event: SubmitEvent<HTMLFormElement>): void => { event.preventDefault(); send(text) }
  const onKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>): void => { if (event.key === 'Enter' && !event.shiftKey && !event.nativeEvent.isComposing) { event.preventDefault(); send(text) } }
  return <section className="chat" aria-label="Chat">
    {model === undefined ? null : <header className="agent-heading"><strong>Office chat</strong><span>{model}</span></header>}
    <div className="conversation"><ol className="turns" aria-live="polite">{turns.map((turn) => <TurnShown key={turn.id} turn={turn} live={model !== undefined} onUndo={() => { undo(turn) }} />)}</ol></div>
    {turns.length === 0 ? <ul className="ideas">{(model === undefined ? ideas : prompts).map((idea) => <li key={idea}><button type="button" onClick={() => { send(idea) }}>{idea}</button></li>)}</ul> : null}
    {model === undefined ? null : <p className="agent-privacy">Messages go to OpenAI. Your files stay local.</p>}
    <form onSubmit={submit}>
      {works ? <p className="soft" role="status">Working</p> : null}
      {place === undefined ? null : <p className="about"><span title={place}>With {place}</span><button type="button" aria-label="Send without the selection" onClick={() => { setWithout(place) }}>×</button></p>}
      <textarea aria-label="Message" placeholder={model === undefined ? 'Ask the agent' : 'What would you like to create?'} maxLength={10000} rows={2} value={text} onKeyDown={onKeyDown} onChange={(event) => { setText(event.currentTarget.value) }} />
      <button type="submit" disabled={works || text.trim() === ''}>Send</button>
    </form>
  </section>
}
function TurnShown({ turn: { asked, about, said, files, request, works, stopped, undone }, live, onUndo }: { readonly live: boolean; readonly turn: Turn; readonly onUndo: () => void }): ReactNode {
  return <li>
    <p className="asked">{asked}{about === undefined ? null : <small>With {about}</small>}</p>
    {files.map((file) => <ArtifactCard key={file.id} id={file.id} kind={file.type} title={file.title} place={file.place} says={file.did} />)}
    {said.map((words) => <p key={words}>{words}</p>)}
    {stopped === undefined ? null : <p role="alert" title={stopped}>{live ? stopped : 'The agent stopped halfway. What it did until then is in the files.'}</p>}
    {request === undefined || works || files.length === 0 ? null : undone === 'yes' ? <p className="soft" role="status">All of this is undone</p> : undone === 'to_decide' ? <p className="soft" role="status">Somebody has worked on this since. Decide beside this what goes back</p> : <button type="button" disabled={undone === 'now'} onClick={onUndo}>Undo all of this</button>}
  </li>
}
