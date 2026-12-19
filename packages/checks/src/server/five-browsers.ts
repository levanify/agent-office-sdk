import type { HasMargin } from '@office/draw'
import type { Turns } from '../long-runs/turns.ts'
import { pause, type Faults } from './faulty-door.ts'
import { LiveFile, type Played, type Servers } from './live-file.ts'

const usual: Faults = { lost: 0.002, doubled: 0.05, cut: 0.01, delay: 12 }
export interface LiveRan { readonly wrong: string | undefined; readonly counts: Readonly<Record<string, number>> }

export async function runFiveBrowsers<Reader extends HasMargin, Writer extends Reader>(servers: Servers, turns: Turns, length: number, played: Played<Reader, Writer>): Promise<LiveRan> {
  const live = await LiveFile.open(servers, played, { seed: turns.seed }), { tabs, id } = live, roll = (most: number): number => Math.floor(turns.next() * most)
  const counts = { edits: 0, refusedHere: 0, byServer: 0, undone: 0, cuts: 0, moves: 0 }
  try {
    live.state.faults = usual
    for (const step of turns.steps(length)) {
      const what = roll(100), tab = tabs[roll(tabs.length)]
      if (tab === undefined) continue
      if (what < 74) {
        const edit = played.next(turns, tab.open.view().reader), made = tab.open.edit([edit], 'An edit')
        turns.say(`${tab.name} ${JSON.stringify(edit)}${made === undefined ? '' : ` refused at once: ${made.refusal.message}`}`)
        if (made === undefined) counts.edits++; else counts.refusedHere++
      } else if (what < 82) {
        const edit = played.next(turns, tab.open.view().reader), reply = await servers.company.boss.on(live.where).tryEdit(id, [edit])
        turns.say(`server ${JSON.stringify(edit)}${'refused' in reply ? ` refused: ${String(reply['message'])}` : ''}`)
        counts.byServer++
      } else if (what < 88) { turns.say(`${tab.name} undo`); void tab.open.undo(); counts.undone++ }
      else if (what < 92) { turns.say(`${tab.name} redo`); void tab.open.redo() }
      else if (what < 96) { turns.say(`${tab.name} loses the line`); tab.door.cut(); counts.cuts++ }
      else if (what < 98) { turns.say('another server takes the file'); await live.moves(); tab.door.cut(); counts.moves++ }
      await pause(step % 7 === 0 ? 60 : roll(15))
    }
    const found = await live.finds()
    return { wrong: found.wrong, counts: { ...counts, ...found.counts } }
  } finally { live.close() }
}
