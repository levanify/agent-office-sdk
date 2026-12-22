import { targetExamples } from './target-examples.data.ts'
import type { Ran } from './standing.ts'

type Example = Pick<Ran, 'file' | 'title'>
type Review = string | readonly [Example, ...(readonly Example[])]
const reviews: ReadonlyMap<string, Review> = new Map<string, Review>([
  ['A04', targetExamples.A04],
  [
    'A08',
    [
      {
        file: 'packages/checks/src/contracts/atomic-batches.test.ts',
        title: 'A08 restores bytes and history on each spreadsheet batch refusal [cap:SDK-LOCAL-BATCH]',
      },
      {
        file: 'packages/checks/src/contracts/atomic-batches.test.ts',
        title: 'A08 restores bytes and history on each presentation batch refusal [cap:SDK-LOCAL-BATCH]',
      },
      {
        file: 'packages/checks/src/contracts/atomic-batches.test.ts',
        title: 'A08 restores bytes and history on each document batch refusal [cap:SDK-LOCAL-BATCH]',
      },
      {
        file: 'packages/checks/src/contracts/atomic-batches.test.ts',
        title:
          'A08 restores bytes and history on every Board batch refusal including the frame provider [cap:SDK-LOCAL-BATCH]',
      },
      {
        file: 'packages/checks/src/contracts/atomic-batches.test.ts',
        title: 'A08 restores bytes and history on each Records batch refusal [cap:SDK-LOCAL-BATCH]',
      },
      {
        file: 'packages/pdf/src/file/atomic-edits.test.ts',
        title:
          'A08 offers one revision-bound batch for all registered PDF edits to editors only [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]',
      },
      {
        file: 'packages/pdf/src/file/atomic-edits.test.ts',
        title:
          'A08 rolls back a PDF link before an invalid outline and an outline before a missing link [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]',
      },
      {
        file: 'packages/pdf/src/file/atomic-edits.test.ts',
        title:
          'A08 reopens both PDF changes and retries the batch, undo and redo once [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]',
      },
      {
        file: 'packages/pdf/src/file/atomic-edits.test.ts',
        title:
          'A08 refuses malformed PDF batches and exhausted identities before publication [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]',
      },
    ],
  ],
  ['A11', targetExamples.A11],
  [
    'F06',
    [
      {
        file: 'packages/checks/src/engines/passive-import.test.ts',
        title: 'F06 leaves a DOCX picture link passive across a text edit [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/engines/passive-import.test.ts',
        title: 'F06 leaves a PPTX picture link passive across a transition edit [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/engines/passive-import.test.ts',
        title: 'F06 leaves XLSM workbook links, web queries and VBA parts passive [cap:WORK-K1]',
      },
    ],
  ],
  ['N02', 'Compare 10,000 accepted random changes with full recalculation for each model'],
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
  [
    'N20',
    [
      {
        file: 'packages/checks/src/server/result-history.test.ts',
        title: 'N20 preserves saved, missing and stale results in reopened versions and downloads [cap:ACTION-FETCH]',
      },
    ],
  ],
  [
    'T08',
    [
      {
        file: 'packages/checks/src/server/search-published.test.ts',
        title: 'T08 keeps draft text, removed words and deleted files out of agent searches [cap:ACTION-SEARCH]',
      },
    ],
  ],
  [
    'P07',
    [
      {
        file: 'packages/checks/src/server/sharing-history.test.ts',
        title:
          'P07 records only approved sharing changes and the recovery of a last-owner departure [cap:ACTION-SHARE]',
      },
      {
        file: 'packages/checks/src/server/sharing-history.test.ts',
        title: 'P07 attributes team, workspace role and file move records to the acting session [cap:ACTION-SHARE]',
      },
    ],
  ],
  [
    'P10',
    [
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title:
          'P10 omits speaker notes only when a destination editor cannot read them at source [cap:CMD-DECK-DUPLICATE-SLIDE]',
      },
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title: 'P10 waits before exposing private chart and statement values to deck readers [cap:CMD-DECK-LINK-TO]',
      },
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title:
          'P10 requires approval before review and keeps a rejected linked draft out of main [cap:CMD-DECK-LINK-TO]',
      },
      {
        file: 'packages/checks/src/server/review-audience.test.ts',
        title: 'P10 revalidates the audience across all reviewed files before a merge [cap:WORK-R4]',
      },
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title: 'P10 requires the owner and a human decision before a move to a wider workspace [cap:ACTION-SHARE]',
      },
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title:
          'P10 keeps a viewer copy private until the restricted source owner can authorize its wider audience [cap:ACTION-SHARE]',
      },
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title: 'P10 rechecks source note visibility when sending a draft to a reviewer [cap:ACTION-SHARE]',
      },
      {
        file: 'packages/checks/src/server/wider-audience.test.ts',
        title: 'P10 rechecks source note visibility when merging a private draft into a shared deck [cap:ACTION-SHARE]',
      },
    ],
  ],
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
  [
    'S05',
    [
      {
        file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
        title:
          'S05 refuses structural edits when a worksheet extension has no URI of its own [cap:CMD-SPREADSHEET-INSERT-ROWS]',
      },
      {
        file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
        title: 'S05 refuses a shift when only a nested element has a recognized URI [cap:CMD-SPREADSHEET-INSERT-ROWS]',
      },
      {
        file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
        title:
          'S05 names unrecognized worksheet extensions and form controls when refusing shifts [cap:CMD-SPREADSHEET-INSERT-ROWS]',
      },
      {
        file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
        title:
          'S05 keeps rows, columns, individual cells and moved cells intact around slicers, pivots and newer charts [cap:CMD-SPREADSHEET-INSERT-ROWS]',
      },
      {
        file: 'packages/sheet/src/file/unsafe-shifts.test.ts',
        title:
          'S05 still shifts a workbook with a recognized extension and list whitespace [cap:CMD-SPREADSHEET-INSERT-ROWS]',
      },
    ],
  ],
  [
    'T02',
    [
      {
        file: 'packages/checks/src/server/named-inserts.test.ts',
        title: 'T02 reuses both inserted rows and a new sheet in one agent batch [cap:ACTION-EDIT]',
      },
    ],
  ],
  [
    'T06',
    [
      {
        file: 'packages/checks/src/server/agent-authority.test.ts',
        title: 'T06 enforces viewer, read-only and removed access across agent operations [cap:ACTION-EDIT]',
      },
    ],
  ],
  [
    'T09',
    [
      {
        file: 'packages/checks/src/beside-chat/chat-embedding.test.ts',
        title: 'T09 keeps the target on retry after losing the first host fetch [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-embedding.test.ts',
        title:
          'T09 preserves the copyable location when only open text survives and server tools are absent [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-embedding.test.ts',
        title: 'T09 ignores unrelated or unreadable text in place of an open result [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-embedding.test.ts',
        title: 'T09 polls and saves in a narrow offline frame after the host drops open metadata [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/beside-chat/quoted-open.test.ts',
        title: 'T09 U02 follows the copyable text link to a sheet name containing a quote [cap:WORK-K1]',
      },
    ],
  ],
  ['T10', 'Verify guide-only onboarding from an empty project with independent sign-in'],
  [
    'T11',
    [
      {
        file: 'packages/checks/src/server/connecting-apps.test.ts',
        title: 'T11 restricts chat searches to current consent and its intended service [cap:ACTION-SEARCH]',
      },
    ],
  ],
  [
    'T12',
    [
      {
        file: 'packages/checks/src/server/registered-operations.test.ts',
        title:
          'T12 exposes an added provider edit with an executable example and keeps private inverses hidden [cap:WORK-K2]',
      },
      {
        file: 'packages/checks/src/contracts/editor-actions.test.ts',
        title:
          'T12 maps every Sheets command and exercises the public workbook edits after reopen [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:ACTION-UNDO]',
      },
      {
        file: 'packages/checks/src/contracts/editor-actions.test.ts',
        title:
          'T12 maps every Decks command and exercises the public slide edits after reopen [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:ACTION-UNDO]',
      },
      {
        file: 'packages/checks/src/contracts/editor-actions.test.ts',
        title:
          'T12 maps every Docs command and exercises the public document edits after reopen [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:ACTION-UNDO]',
      },
      {
        file: 'packages/checks/src/server/registered-operations.test.ts',
        title:
          'T12 lists every public Office edit with its role and version over typed HTTP and MCP calls [cap:ACTION-FETCH]',
      },
      {
        file: 'packages/checks/src/contracts/editor-actions.test.ts',
        title:
          'T12 rejects missing routes, unsupported controls and screen exclusions that hide file edits [cap:ACTION-EDIT]',
      },
      {
        file: 'packages/checks/src/contracts/editor-actions.test.ts',
        title:
          'T12 checks each presenter command against the public session input and rejects implicit control [cap:ACTION-SESSION]',
      },
    ],
  ],
  [
    'T13',
    [
      {
        file: 'packages/core/src/define/action-client.test.ts',
        title: 'T13 keeps a prepared edit unchanged across ambiguous retries [cap:WORK-K1]',
      },
      {
        file: 'packages/core/src/define/action-client.test.ts',
        title: 'T13 validates both directions without dispatching unknown fields [cap:WORK-K1]',
      },
      {
        file: 'packages/core/src/define/action-client.test.ts',
        title: 'T13 preserves transport failures and rejects non-JSON edit data before a call [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/server/typed-actions.test.ts',
        title: 'T13 restores one acknowledged revision after a lost typed reply and a concurrent edit [cap:WORK-K1]',
      },
      {
        file: 'packages/core/src/define/action-data.test.ts',
        title: 'T13 refuses circular or over-deep data before dispatch and accepts shared values [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/server/typed-pages.test.ts',
        title:
          'T13 pages an oversized reply across typed transports and rejects stale or foreign cursors [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/server/installed-actions.test.ts',
        title: 'T13 retries through the public entry point of an offline SDK installation [cap:WORK-K1]',
      },
    ],
  ],
  [
    'U02',
    [
      {
        file: 'packages/checks/src/beside-chat/quoted-open.test.ts',
        title: 'T09 U02 follows the copyable text link to a sheet name containing a quote [cap:WORK-K1]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-links.test.ts',
        title: 'U02 follows an old chat link to the exact cell and current value on a quoted sheet [cap:ACTION-OPEN]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-links.test.ts',
        title: 'U02 identifies the linked hidden sheet while navigating without unhiding it [cap:ACTION-OPEN]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-links.test.ts',
        title: 'U02 explains a deleted chat target without selecting the same cell on another sheet [cap:ACTION-OPEN]',
      },
      {
        file: 'packages/checks/src/beside-chat/chat-links.test.ts',
        title: 'U02 refuses a forwarded chat link without revealing the workbook [cap:ACTION-OPEN]',
      },
    ],
  ],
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
