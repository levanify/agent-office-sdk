import type { ReactNode } from 'react'
import type { Me, PlanAndUse } from '../connection/person-pages.ts'
import { Loads } from '../controls/loads.tsx'
import { useMoments } from '../hooks/moment.ts'
import { originOf } from '../hooks/page.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'

export function ThisOrganisation({ me }: { readonly me: Me }): ReactNode {
  const { planAndUse } = useConnection(), { settings } = useOffice(), pages = `${originOf(settings.server)}/organisation`
  return <section className="ao-part">
    <h2>This organisation</h2>
    <Loads from={planAndUse} says="Getting the plan" lines={3}>{(its) => <PlanShown its={its} ended={me.onlyReads === true} />}</Loads>
    <p>Moving takes all files, people and sharing along. After deleting, an administrator can bring everything back for 30 days. Both begin on a page of their own, and nothing happens before you confirm it there.</p>
    <div className="ao-page-buttons"><a className="ao-press" data-look="plain" href={`${pages}/move`}>Move to another server</a><a className="ao-press" data-look="plain" href={`${pages}/delete`}>Delete this organisation</a></div>
  </section>
}
function PlanShown({ its: { plan, endsAt, files, people, agentWork }, ended }: { readonly its: PlanAndUse; readonly ended: boolean }): ReactNode {
  const moments = useMoments(), of = ({ used, most }: PlanAndUse['files']): string => most === undefined ? used.toLocaleString() : `${used.toLocaleString()} of ${most.toLocaleString()}`
  const rows = [
    ...plan === undefined ? [] : [{ says: 'Plan', is: plan }], ...endsAt === undefined ? [] : [{ says: ended ? 'Ended' : 'Ends', is: moments.day(endsAt) }],
    { says: 'Files outside the bin', is: of(files) }, { says: 'People', is: of(people) }, { says: 'Steps of agent work today', is: of(agentWork) },
  ]
  return <ul className="ao-people">{rows.map(({ says, is }) => <li key={says}><span className="ao-who"><b>{says}</b></span><span className="ao-hint">{is}</span></li>)}</ul>
}
