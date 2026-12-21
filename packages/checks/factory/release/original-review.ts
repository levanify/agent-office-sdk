import type { Ran } from './standing.ts'

type Example = Pick<Ran, 'file' | 'title'>
type Review = string | readonly [Example, ...(readonly Example[])]
const reviews: ReadonlyMap<string, Review> = new Map<string, Review>([
  ['A04', 'Follow rows, shapes and paragraphs after insertion for every edit'],
  ['A11', 'Reject missing, duplicate and foreign targets for every edit'],
  [
    'C02',
    [
      {
        file: 'packages/checks/src/contracts/action-evolution.test.ts',
        title:
          'C02 reads extended MCP search results and future refusal codes with older contracts [cap:ACTION-SEARCH]',
      },
    ],
  ],
  [
    'C03',
    [
      {
        file: 'packages/checks/src/contracts/action-evolution.test.ts',
        title:
          'C03 refuses misspelled dependencies and future fields before editing through each door [cap:ACTION-EDIT]',
      },
    ],
  ],
  [
    'G01',
    [
      {
        file: 'packages/checks/src/server/nested-folders.test.ts',
        title:
          'G01 preserves nested folder identities through moves, name collisions, limits and undo [cap:ACTION-EDIT]',
      },
    ],
  ],
  ['N15', 'Compare all required calculation runtimes with accurate engine identities'],
  ['P07', 'Record the actor and time of each sharing change including last owner departure'],
  ['P10', 'Prove widening access is subject to sharing checks for people and agents'],
  [
    'R03',
    [
      {
        file: 'packages/checks/src/speed/sheet-editor.test.ts',
        title:
          'R03 misses no picture while it scrolls 100,000 cells with rules and charts, and a few for each change by others when the processor is four times slower',
      },
    ],
  ],
  [
    'R08',
    [
      {
        file: 'packages/checks/src/speed/sheet-editor.test.ts',
        title:
          'R08 notices a version that is a little slower, or slower only with charts, names the function, and does not blame the same version',
      },
    ],
  ],
  ['S05', 'Refuse unsafe structural shifts of unknown workbook content'],
  [
    'T06',
    [
      {
        file: 'packages/checks/src/server/agent-authority.test.ts',
        title: 'T06 enforces viewer, read-only and removed access across agent operations [cap:ACTION-EDIT]',
      },
    ],
  ],
  ['T09', 'Embed chat offline, in a small window and with hidden data stripped'],
  ['T10', 'Verify guide-only onboarding from an empty project with independent sign-in'],
  ['T11', 'Reject expired, revoked and wrong-audience chat app authorizations'],
  ['T12', 'Account for every editor operation and exclude person-only settings'],
  ['T13', 'Compare SDK, MCP and HTTP through refusals, conflicts, retries and large replies'],
  ['U02', 'Open chat links with hidden, deleted, inaccessible and changed targets'],
  ['V02', 'Compare local, hosted and self-hosted behavior with independent backing services'],
])

export function missingExamples(required: readonly Example[], ran: readonly Ran[]): string[] {
  return required
    .filter(({ file, title }) => {
      const cases = ran.filter((test) => test.file === file && test.title === title)
      return cases.length !== 1 || cases[0]?.state !== 'passed'
    })
    .map((test) => test.title)
}
export function coverageGap(id: string, ran: readonly Ran[]): string | undefined {
  const required = reviews.get(id)
  if (required === undefined) return undefined
  const reason = typeof required === 'string' ? required : missingExamples(required, ran).join(', ')
  return reason.length > 0 ? 'Coverage review required for ' + id + '. ' + reason : undefined
}
