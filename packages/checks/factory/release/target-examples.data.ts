export const targetExamples = {
  A04: [
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title: 'A04 follows every addressed spreadsheet command after insertion [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title: 'A04 follows every addressed deck command after insertion [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title: 'A04 follows every addressed document command after insertion [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title:
        'A04 keeps the first section boundary on the original slide through PPTX after a peer insertion [cap:CMD-DECK-SET-SLIDE]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title: 'A04 follows Board targets after a frame insertion and retries conflicting stack order [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title: 'A04 follows record targets after row insertion and retries conflicting outline order [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title:
        'A04 deletes the original record after insertion without an outline rewrite [cap:CMD-RECORDS-DELETE-RECORD]',
    },
    {
      file: 'packages/pdf/src/file/page-targets.test.ts',
      title:
        'A04 preserves both PDF destination IDs after prepending a page [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]',
    },
  ],
  A11: [
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title: 'A11 refuses missing and foreign spreadsheet targets without mutation [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title: 'A11 refuses missing and foreign deck targets without mutation [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/office-targets.test.ts',
      title: 'A11 refuses missing and foreign document targets without mutation [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title: 'A11 refuses missing, repeated and foreign Board targets [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title: 'A11 refuses missing, repeated and foreign record targets [cap:ACTION-EDIT]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title: 'A11 refuses duplicate field identifiers while creating a table [cap:CMD-RECORDS-CREATE-TABLE]',
    },
    {
      file: 'packages/checks/src/contracts/other-targets.test.ts',
      title:
        'A11 refuses inaccessible picture uploads and duplicate or absent diagram nodes [cap:CMD-BOARD-INSERT-PICTURE] [cap:CMD-BOARD-INSERT-DIAGRAM]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet deleteRows target in rows [cap:CMD-SPREADSHEET-DELETE-ROWS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet deleteColumns target in columns [cap:CMD-SPREADSHEET-DELETE-COLUMNS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet setGroup target in rows [cap:CMD-SPREADSHEET-SET-GROUP]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet setHidden target in rows [cap:CMD-SPREADSHEET-SET-HIDDEN]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet setSize target in rows [cap:CMD-SPREADSHEET-SET-SIZE]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet setScenario target in inputs [cap:CMD-SPREADSHEET-SET-SCENARIO]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet setPageSetup target in printArea [cap:CMD-SPREADSHEET-SET-PAGE-SETUP]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated spreadsheet setPageSetup target in breaksBeforeRows [cap:CMD-SPREADSHEET-SET-PAGE-SETUP]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated spreadsheet setPageSetup target in breaksBeforeColumns [cap:CMD-SPREADSHEET-SET-PAGE-SETUP]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated spreadsheet protectSheet target in editable [cap:CMD-SPREADSHEET-PROTECT-SHEET] [cap:SH-70] [cap:SH-71]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet deleteShapes target in shapes [cap:CMD-SPREADSHEET-DELETE-SHAPES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated spreadsheet replaceText search scope [cap:CMD-SPREADSHEET-REPLACE-TEXT] [cap:SH-09]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated spreadsheet updateLinks target in links [cap:CMD-SPREADSHEET-UPDATE-LINKS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated spreadsheet confirmResults target in reviewed [cap:CMD-SPREADSHEET-CONFIRM-RESULTS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck deleteTableRows target in rows [cap:CMD-DECK-DELETE-TABLE-ROWS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck deleteTableColumns target in columns [cap:CMD-DECK-DELETE-TABLE-COLUMNS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck arrangeShapes target in shapes [cap:CMD-DECK-ARRANGE-SHAPES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck copyShapes target in shapes [cap:CMD-DECK-COPY-SHAPES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck deleteShapes target in shapes [cap:CMD-DECK-DELETE-SHAPES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck groupShapes target in shapes [cap:CMD-DECK-GROUP-SHAPES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck setPosition target in shapes [cap:CMD-DECK-SET-POSITION]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck setShapeStyle target in shapes [cap:CMD-DECK-SET-SHAPE-STYLE]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck deleteSlides target in slides [cap:CMD-DECK-DELETE-SLIDES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck moveSlides target in slides [cap:CMD-DECK-MOVE-SLIDES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck setBackground target in slides [cap:CMD-DECK-SET-BACKGROUND]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck setFooter target in slides [cap:CMD-DECK-SET-FOOTER]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck replaceText search scope [cap:CMD-DECK-REPLACE-TEXT]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated deck updateLinks target in links [cap:CMD-DECK-UPDATE-LINKS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document deleteTableRows target in rows [cap:CMD-DOCUMENT-DELETE-TABLE-ROWS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated document deleteTableColumns target in columns [cap:CMD-DOCUMENT-DELETE-TABLE-COLUMNS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document deleteBlocks target in blocks [cap:CMD-DOCUMENT-DELETE-BLOCKS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document moveBlocks target in blocks [cap:CMD-DOCUMENT-MOVE-BLOCKS]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document setPosition target in shapes [cap:CMD-DOCUMENT-SET-POSITION]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated document setList target in paragraphs [cap:CMD-DOCUMENT-SET-LIST] [cap:DO-12] [cap:DO-13]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document setParagraphStyle target in at [cap:CMD-DOCUMENT-SET-PARAGRAPH-STYLE]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title:
        'A11 refuses a repeated document setBibliographySource target in citeAt [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document replaceText search scope [cap:CMD-DOCUMENT-REPLACE-TEXT] [cap:DO-06]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document reviewChanges target in changes [cap:CMD-DOCUMENT-REVIEW-CHANGES]',
    },
    {
      file: 'packages/checks/src/contracts/repeated-targets.test.ts',
      title: 'A11 refuses a repeated document updateLinks target in links [cap:CMD-DOCUMENT-UPDATE-LINKS]',
    },
    {
      file: 'packages/pdf/src/file/page-targets.test.ts',
      title:
        'A11 refuses missing and foreign PDF links and bookmark pages without history [cap:CMD-PDF-SET-BOOKMARKS] [cap:CMD-PDF-SET-LINK-TARGET]',
    },
  ],
  T10: [
    {
      file: 'packages/checks/src/server/guide-archives.test.ts',
      title: 'T10 installs the full dependency graph declared by the embedding guide in an empty project [cap:WORK-H4]',
    },
    {
      file: 'packages/checks/src/beside-chat/guide-sign-in.test.ts',
      title: 'T10 creates and reopens a private budget with the signed embedding guide [cap:WORK-H4]',
    },
  ],
} as const
