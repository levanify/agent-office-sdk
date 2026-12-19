import type { ModelDifference } from './compared-with-excel.ts'

export const knownModels: ReadonlyMap<string, readonly ModelDifference[]> = new Map([
  ['f5724c30f462d39d', []],
  ['44daeacca7b3b7b8', []],
  ['c04b7a84bf83160d', []],
  ['e19dd32bd26151f6', []],
  ['2e81c8507e72431c', []],
  ['c5b938d35167f1e2', []],
  ['4d6b8ab172ab4244', [
    { cell: '16!R25C33', ours: '4e21dd0c463e6e69' },
  ]],
  ['ce22762758595ae0', [
    { cell: '4!R59C141', ours: '98f4ba75c04cfe3e' },
    { cell: '4!R86C134', ours: '41d7a1bc758c91be' },
    { cell: '5!R17C204', ours: 'ffe1f3ad7bbc4615' },
    { cell: '5!R17C205', ours: '13d430f6172cce14' },
    { cell: '5!R18C204', ours: '7dbc63767f15baa3' },
    { cell: '5!R18C205', ours: '77007caef2d3a980' },
    { cell: '5!R48C204', ours: '63f5a17e0c78b202' },
    { cell: '5!R49C198', ours: 'e41e1560ea743934' },
    { cell: '5!R49C204', ours: '20487b7be4b5b8d5' },
  ]],
  ['93b92e83af6bcf3c', [
    { cell: '4!R59C141', ours: '2e216f761115d2e3' },
    { cell: '4!R86C134', ours: '9d96bb131df8b647' },
    { cell: '5!R17C204', ours: '28b2621e70e49d73' },
    { cell: '5!R17C205', ours: '297029b88bf8c1e0' },
    { cell: '5!R18C204', ours: 'f073fe6e4dfe84f9' },
    { cell: '5!R18C205', ours: '12ebc83dd8824f2a' },
    { cell: '5!R48C204', ours: 'a913bbacae80776a' },
    { cell: '5!R49C198', ours: '402384a91efbb698' },
    { cell: '5!R49C204', ours: '597dd70cdb7c1594' },
  ]],
  ['ad4c972a1923cdf3', []],
  ['c09e965efa0c4866', []],
  ['e7c531b39734ec17', []],
])
