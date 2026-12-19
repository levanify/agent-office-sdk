const kilobyte = 1024, megabyte = 1024 * kilobyte

export const limits = {
  inAMinute: {
    key: 600, person: 1_500, organisation: 20_000, addressWithoutKey: 3_000,
    oneLink: 30, linksFromOneAddress: 600, signInsToOneAccountFromOneAddress: 10, signInsToOneAccount: 100, signInsFromOneAddress: 300, newAccountsFromOneAddress: 60, trialsFromOneAddress: 10, trialsFromEverybody: 300,
    peopleSignedInByOneApplication: 1_200, newAppsFromOneAddress: 60, exchangesFromOneAddress: 1_200, messagesOnOneLine: 6_000,
  },
  atOnce: { transactions: 12, workers: 2, waitingForWorkers: 40, waitingForWorkersOfOneOrganisation: 20, messagesWaitingOnOneLine: 300, lines: 10_000, linesOfOnePerson: 100, silentLinesFromOneAddress: 100 },
  shareOfTransactions: [5 / 6, 1 / 2, 1 / 3], shareOfWorkers: [2 / 3, 1 / 2],
  bytes: { request: 8 * megabyte, message: 8 * megabyte, upload: 100 * megabyte, form: 64 * kilobyte, description: 64 * kilobyte },
  seconds: { untilSomebodySaysHello: 20, forOneRequest: 600, forTheHeaders: 20, betweenRequests: 75 },
  json: { values: 500_000, depth: 64 },
  callsInOneMessage: 50,
  work: { onTheSpot: 2_000_000, apart: 400_000_000 },
} as const
