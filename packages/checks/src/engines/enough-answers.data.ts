export const datesAndBonds: ReadonlySet<string> = new Set([
  'DATE', 'DATEVALUE', 'DAY', 'DAYS', 'DAYS360', 'EDATE', 'EOMONTH', 'HOUR', 'MINUTE', 'SECOND', 'TIME', 'NETWORKDAYS', 'NETWORKDAYS.INTL', 'WORKDAY', 'WORKDAY.INTL', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM', 'YEARFRAC', 'DATEDIF', 'MONTH', 'YEAR',
  'PRICE', 'YIELD', 'DURATION', 'MDURATION', 'ACCRINT', 'DISC', 'COUPNUM', 'COUPPCD', 'COUPNCD', 'COUPDAYS', 'COUPDAYBS', 'TBILLPRICE', 'TBILLYIELD', 'XIRR', 'XNPV', 'RATE',
])
export const notCounted: ReadonlyMap<string, string> = new Map([
  ...['NOW', 'TODAY', 'RAND', 'RANDBETWEEN'].map((name) => [name, 'It gives something else each time. Cases of its own check the rule'] as const),
  ...['TRUE', 'FALSE', 'PI', 'NA'].map((name) => [name, 'It takes no inputs, so there is one answer'] as const),
])
export const waiting: ReadonlyMap<string, number> = new Map([])
