import { actions } from '@office/core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { firmFor, TaskRun, type Firm } from './does-a-task.ts'
import type { Step, Task } from './finance-tasks.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { alike } from './task-states.ts'
import { tasksBetweenFiles } from './tasks-between-files.ts'
import { tasksInDecks } from './tasks-in-decks.ts'
import { tasksInDocuments } from './tasks-in-documents.ts'
import { tasksInModels } from './tasks-in-models.ts'
import { company } from './test-office.ts'

const tasks: readonly Task[] = [...tasksInModels, ...tasksInDecks, ...tasksInDocuments, ...tasksBetweenFiles], only = process.env['TASKS']?.split(';')
const usedIn = (step: Step): readonly string[] => ('refused' in step ? usedIn(step.step) : 'makes' in step ? ['create', ...(step.edits === undefined ? [] : ['edit'])] : 'sends' in step ? ['upload'] : 'edits' in step ? ['edit'] : [step.act])
describe('fifty pieces of work that people in finance ask for', () => {
  let real: RealOffice, overTools: Firm, overAddresses: Firm
  beforeAll(async () => {
    real = await realOffice()
    overTools = await firmFor(real, await company(real.office, 'northgate'))
    overAddresses = await firmFor(real, await company(real.office, 'southgate'))
  }, 300_000)
  afterAll(() => real.close())

  it('C09 are fifty, each with its own name, and they need every action and every kind of file', () => {
    expect(tasks).toHaveLength(50)
    expect(new Set(tasks.map((t) => t.name)).size).toBe(50)
    expect([...new Set(tasks.flatMap((t) => t.does.flatMap(usedIn)))].toSorted()).toEqual(Object.keys(actions).toSorted())
  })
  it.each(tasks.filter((t) => only === undefined || only.includes(t.name)))('C09 $name: ends as it was asked, and is the same over MCP and over HTTP', async (task) => {
    const told: { readonly said: string; readonly saved: string }[] = []
    for (const [firm, through] of [[overTools, (who) => overMcp(who, real.origin)], [overAddresses, (who) => overHttp(who, real.origin).caller]] satisfies readonly (readonly [Firm, Parameters<typeof TaskRun.begin>[1]])[]) {
      const run = await TaskRun.begin(firm, through, task), as = alike()
      await run.does()
      await run.finds()
      told.push({ said: as(run.replies), saved: as(await run.states()) })
      expect(await run.judges()).toEqual([])
    }
    expect(told[1]?.said).toBe(told[0]?.said)
    expect(told[1]?.saved).toBe(told[0]?.saved)
  }, 300_000)
})
