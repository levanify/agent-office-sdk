import { expect, it } from 'vitest'
import { ExampleAgent, type Say } from '../../../../app/src/server/example-agent.ts'
import { ChatFailure } from '../../../../app/src/server/openai-chat.ts'
import { openFiles, type Files } from '../server/changed-in-office.ts'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'

const output = (plan: object): Response => Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify(plan) }] }] })
async function turn({ boss, origin }: Files) {
  const { key } = await agentOf(boss), lines: Parameters<Say>[0][] = []
  const agent = new ExampleAgent({ office: origin, key, generation: 'g1' }, (line) => { lines.push(line) }, () => Promise.resolve())
  return { agent, lines }
}
async function workbook({ boss }: Files) {
  const file = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Forecast' }))
  const revision = numberIn(await boss.edit(file, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[17, 823]] }]))
  return { file, place: 'Sheet1!A1', revision }
}

it('U05 withholds an answer when the selected value changes during inference [cap:CHAT-INSPECT]', async () => {
  const files = await openFiles()
  try {
    const { agent, lines } = await turn(files), selection = await workbook(files)
    const answer = agent.selected(async (input) => {
      expect(JSON.stringify(input)).toContain('"value":17'.replaceAll('"', '\\"'))
      expect(JSON.stringify(input)).not.toContain('823')
      await files.boss.edit(selection.file, [{ edit: 'setCells', at: selection.place, values: [[21]] }])
      return output({ reply: 'Seventeen' })
    }, { text: 'What is selected?', selection, mode: 'read' }, new AbortController().signal)
    await expect(answer).rejects.toThrow('The file changed')
    expect(lines.map((line) => line.kind)).toEqual(['request'])
    expect(await files.boss.read(selection.file)).toMatchObject({ revision: selection.revision + 1, cells: [[{ value: 21 }, { value: 823 }]] })
  } finally { await files.close() }
}, 60_000)

it('U03 refuses a selection edit after an unrelated write during inference [cap:CHAT-EDIT]', async () => {
  const files = await openFiles()
  try {
    const { agent, lines } = await turn(files), selection = await workbook(files)
    const answer = agent.selected(async () => {
      await files.boss.edit(selection.file, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[35]] }])
      return output({ reply: 'Replace', changes: [{ index: 0, value: 99 }] })
    }, { text: 'Set this to 99', selection, mode: 'edit' }, new AbortController().signal)
    await expect(answer).rejects.toThrow(ChatFailure)
    expect(lines.map((line) => line.kind)).toEqual(['request'])
    expect(await files.boss.read(selection.file)).toMatchObject({ revision: selection.revision + 1, cells: [[{ value: 17 }, { value: 35 }]] })
  } finally { await files.close() }
}, 60_000)
