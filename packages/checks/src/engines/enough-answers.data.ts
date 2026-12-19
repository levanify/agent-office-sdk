export const datesAndBonds: ReadonlySet<string> = new Set([
  'DATE', 'DATEVALUE', 'DAY', 'DAYS', 'DAYS360', 'EDATE', 'EOMONTH', 'HOUR', 'MINUTE', 'SECOND', 'TIME', 'NETWORKDAYS', 'NETWORKDAYS.INTL', 'WORKDAY', 'WORKDAY.INTL', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM', 'YEARFRAC', 'DATEDIF', 'MONTH', 'YEAR',
  'PRICE', 'YIELD', 'DURATION', 'MDURATION', 'ACCRINT', 'DISC', 'COUPNUM', 'COUPPCD', 'COUPNCD', 'COUPDAYS', 'COUPDAYBS', 'TBILLPRICE', 'TBILLYIELD', 'XIRR', 'XNPV', 'RATE',
])
export const notCounted: ReadonlyMap<string, string> = new Map([
  ['NOW', 'It gives something else each time. Cases of its own check the rule'],
  ['TODAY', 'It gives something else each time. Cases of its own check the rule'],
  ['RAND', 'It gives something else each time. Cases of its own check the rule'],
  ['RANDBETWEEN', 'It gives something else each time. Cases of its own check the rule'],
  ['TRUE', 'It takes no inputs, so there is one answer'],
  ['FALSE', 'It takes no inputs, so there is one answer'],
  ['PI', 'It takes no inputs, so there is one answer'],
  ['NA', 'It takes no inputs, so there is one answer'],
])
