import { defineTable, given, sql } from './db/table.ts'

export const plan = defineTable('plan', {
  put: { run: sql`select door.put_plan(${given('organisation')}, ${given('name')}, ${given('files')}, ${given('people')}, ${given('agentWork')}, ${given('requests')}, ${given('waits')}, ${given('endsAt')})` },
  countAgentWork: { run: sql`select door.count_agent_work(${given('more')}, ${given('allTrials')})` },
})
