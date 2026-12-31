export interface KnownFault {
  readonly run: string
  readonly seed: number
  readonly length: number
  readonly begins: string
}
export const knownFaults: readonly KnownFault[] = [
  { run: 'chart-uploaded-sheet', seed: 3630054, length: 8, begins: 'The mark Oceania/West stands on the row East' },
  {
    run: 'chart-uploaded-sheet',
    seed: 3630133,
    length: 8,
    begins: 'The two orders end differently: at><c:val><c:numRef><c:f>#REF!</c:f>',
  },
  {
    run: 'chart-office',
    seed: 3630051,
    length: 30,
    begins:
      'from open-xml-sdk/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/Robustness/OFCAT/00D4EE78301DA16F3BF92631CA9B68E6.xlsx g_1a0: Undo of all steps gave something else: ><c:numRef><c:f>Sheet1!$C$3:$C$8</c:f>',
  },
  {
    run: 'chart-office',
    seed: 3630137,
    length: 30,
    begins:
      'from open-xml-sdk/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestFiles/Spreadsheet.xlsx g_1a0: Undo of all steps gave something else: "http://schemas.microsoft.com/office/2011/relationships/chartStyle"\nxl/charts/chart1.xml\n xmlns:a=',
  },
  {
    run: 'chart-office',
    seed: 3640131,
    length: 30,
    begins:
      'from open-xml-sdk/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/Robustness/OFCAT/00D4EE78301DA16F3BF92631CA9B68E6.xlsx g_1a0: Undo of all steps gave something else: ><c:numRef><c:f>Sheet1!$C$3:$C$8</c:f>',
  },
  { run: 'doc-two-contents', seed: 3640096, length: 8, begins: 'The two orders end differently. word/document.xml: ' },
  { run: 'sheet-undo', seed: 3640056, length: 50, begins: 'Done again, it is something else: ' },
]
export const isKnown = (run: string, seed: number, length: number, wrong: string): boolean =>
  knownFaults.some(
    (one) => one.run === run && one.seed === seed && one.length === length && wrong.startsWith(one.begins),
  )
