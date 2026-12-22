interface ReviewedRun {
  readonly id: string
  readonly file: string
  readonly prior: string
  readonly current: string
  readonly first: string
  readonly repeat: string
  readonly correction?: string
  readonly reports: readonly string[]
}
export const reviewedRuns: readonly ReviewedRun[] = [
  {
    id: 'SH-70',
    file: 'packages/checks/src/beside-chat/protected-focus.test.ts',
    prior: '93ff213c9936c8897565e7c4b5659f48d2d91a4325647abc87d29ea135ee8491',
    current: '766c344fc3697f555eabc4ebdad0b0b6bd9d46fa66e47a8a669f931bf3d4d9f2',
    first: 'c001acf1a513dbf708185533faf42f5bb0b6ab02',
    repeat: '59b30ed4c21e636b06c8b718523e0c81b9e960c8',
    reports: [
      '00d31fa2984b587e92777b1bebcc8d1b098e63adb6ed49fb53308092385a6c18',
      'f135f112f896b18665749caff1d4d685e76c47dd8e90ad1cbce0ba50fc12720a',
      '53babbabb640ae2fe756259a536d0beab2381d751713653b9a0fd7f2158badbd',
      '038cce473aa52fca65fd84236f567118d567b83e6c68afc9bca574c0e7173ce6',
    ],
  },
  {
    id: 'SH-71',
    file: 'packages/sheet/src/changing/principal-gate.test.ts',
    prior: '8cadaa63701e3b477fb4e37dc375bcfedbb89d31490378cdb407a7f43515d44d',
    current: '0ec2045dadf81b4ffd64658e4c33b0f73a35489a11064ba8794c195e6c420068',
    first: '0075ae686a76f6ca34b4704a3e06741a9ea68af1',
    repeat: 'e6363ec32c94fdc2f67b0cab9f6a6d2d8513d143',
    correction: '1772d28aa865245b3835cc4cfa3f48cf6ca83ec4b6d66abdbd41e5661001c9b8',
    reports: [
      '3d852c13694be1db6c27e62ad1dde5b60d9cd5816e6a02e55fbfbae162cd0cc6',
      '24d52808b1d81b784f1e94e0be6ca00a69afd63567da5f835ffc6cda90fb963d',
      '8f22ef6f417d2f2a21b3d15f2ea59252047d2f6f92597b078e8c6fc8cede5a11',
      '39be7f2b711159656add308d5d20f591ad0961408daac95a05dda8f2dbaff973',
      '1772d28aa865245b3835cc4cfa3f48cf6ca83ec4b6d66abdbd41e5661001c9b8',
    ],
  },
]
