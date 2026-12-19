import { isRefusal, type StoredEdit } from '@office/core'
import { lostNumber, withoutLost } from '@office/draw'
import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import { showInField } from './link-fields.ts'
import { changedFields } from './linked-text.ts'
import { changes } from './targets.ts'

export function withoutNumbers(deck: DeckReader, lost: ReadonlySet<string>): readonly StoredEdit[] {
  const links = deck.margin.links.filter((l) => lost.has(l.id)), { changes: shown } = changedFields(deck, links.filter((l) => l.kind !== 'embeds'), (body, mark) => showInField(body, mark, lostNumber))
  const charts = [...new Set(links.filter((l) => l.kind === 'embeds').map((l) => l.at))].flatMap((at): readonly DeckChange[] => { const step = withoutLost(deck, at, (l) => lost.has(l.id)); return step === undefined || isRefusal(step) ? [] : [{ kind: 'chart', step }] })
  return shown.length + charts.length === 0 ? [] : [{ edit: 'putBack', version: 1, recorded: changes(deck, [...shown, ...charts]) }]
}
