import { isRefusal, type Context, type StoredEdit } from '@office/core'
import { lostNumber, withoutLost } from '@office/draw'
import { chartsRead } from './charts.ts'
import type { DocReader } from './doc.ts'
import { showLink } from './link-controls.ts'
import { Making } from './making.ts'
import type { Step } from './steps.ts'

export function withoutNumbers(doc: DocReader, lost: ReadonlySet<string>, context: Context): readonly StoredEdit[] {
  const links = doc.margin.links.filter((l) => lost.has(l.id)), making = new Making(doc, context), shown = links.filter((l) => l.kind !== 'embeds' && showLink(making, { ...l, shown: lostNumber }))
  const charts = [...new Set(links.filter((l) => l.kind === 'embeds').map((l) => l.at))].flatMap((at): readonly Step[] => { const step = withoutLost(chartsRead(doc), at, (l) => lost.has(l.id)); return step === undefined || isRefusal(step) ? [] : [{ kind: 'chart', step }] })
  return shown.length + charts.length === 0 ? [] : [{ edit: 'putBack', version: 1, recorded: making.alsoInContents(charts) }]
}
