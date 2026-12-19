import { randomBytes } from 'node:crypto'
import { vi } from 'vitest'
import type { Place } from './test-office.ts'

export interface Paused { readonly reached: () => Promise<void>; readonly goOn: () => Promise<void>; readonly drop: () => Promise<void> }
const until = (holds: () => Promise<boolean>, what: string): Promise<void> => vi.waitFor(async () => { if (!await holds()) throw new Error(`This never happened: ${what}`) }, { timeout: 15_000, interval: 10 })
export async function pausedAfter(place: Place, event: 'insert' | 'update' | 'delete', table: string, when: string): Promise<Paused> {
  const name = `pause_${randomBytes(4).toString('hex')}`, { ask } = place.database
  await ask(`create sequence ${name}_here`)
  await ask(`create sequence ${name}_go`)
  await ask(`create function ${name}() returns trigger language plpgsql security definer as $$ begin perform nextval('public.${name}_here');
    for n in 1..2000 loop exit when (select is_called from public.${name}_go); perform pg_sleep(0.01); end loop; return null; end $$`)
  await ask(`create trigger ${name} after ${event} on ${table} for each row when (${when}) execute function ${name}()`)
  const wasCalled = async (which: string): Promise<boolean> => (await ask(`select is_called from ${name}_${which}`))[0]?.['is_called'] === true
  return {
    reached: () => until(() => wasCalled('here'), `${event} of ${table} where ${when}`),
    goOn: async () => { await ask(`select nextval('${name}_go')`) },
    drop: async () => { await ask(`drop trigger ${name} on ${table}`) },
  }
}
export async function waitsOrEnds(place: Place, work: Promise<unknown>): Promise<void> {
  const state = { ended: false }
  void Promise.allSettled([work]).then(() => { state.ended = true })
  await until(async () => state.ended || Number((await place.database.ask('select count(*)::int as n from pg_stat_activity a join pg_stat_activity b on b.pid = any (pg_blocking_pids(a.pid)) where a.datname = current_database() and b.wait_event = $1', ['PgSleep']))[0]?.['n']) > 0, 'the work waits for what is paused, or ends')
}
