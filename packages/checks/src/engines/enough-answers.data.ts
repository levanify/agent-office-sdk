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
export const waiting: ReadonlyMap<string, number> = new Map([
  ['ACCRINT', 51], ['AGGREGATE', 5], ['AVERAGEA', 3], ['AVERAGEIF', 0], ['AVERAGEIFS', 1], ['BYCOL', 0], ['BYROW', 0], ['CEILING.MATH', 4], ['CELL', 5], ['CHOOSE', 6],
  ['CLEAN', 3], ['CODE', 5], ['COLUMN', 6], ['COLUMNS', 11], ['CONCAT', 2], ['CORREL', 1], ['COUNTBLANK', 3], ['COUPDAYBS', 1], ['COUPDAYS', 1], ['COUPNCD', 1],
  ['COUPNUM', 1], ['COUPPCD', 1], ['COVARIANCE.P', 1], ['COVARIANCE.S', 1], ['CUMIPMT', 2], ['CUMPRINC', 2], ['DATEDIF', 3], ['DATEVALUE', 0], ['DAYS', 2], ['DB', 7],
  ['DDB', 6], ['DISC', 1], ['DURATION', 49], ['EDATE', 7], ['EFFECT', 1], ['EXACT', 9], ['EXP', 9], ['FILTER', 6], ['FIND', 10], ['FLOOR.MATH', 4],
  ['FORECAST', 1], ['FORECAST.LINEAR', 1], ['GEOMEAN', 1], ['GROWTH', 3], ['HARMEAN', 1], ['HYPERLINK', 1], ['IFNA', 8], ['IFS', 3], ['INTERCEPT', 2], ['IPMT', 5],
  ['ISERR', 0], ['ISEVEN', 7], ['ISFORMULA', 0], ['ISLOGICAL', 9], ['ISNONTEXT', 10], ['ISODD', 6], ['ISOWEEKNUM', 1], ['ISREF', 8], ['ISTEXT', 11], ['LAMBDA', 0],
  ['LET', 0], ['LINEST', 2], ['MAKEARRAY', 0], ['MAP', 0], ['MAXA', 7], ['MAXIFS', 0], ['MDURATION', 49], ['MINA', 7], ['MINIFS', 0], ['MINVERSE', 6],
  ['MROUND', 2], ['N', 0], ['NETWORKDAYS', 3], ['NETWORKDAYS.INTL', 4], ['NOMINAL', 1], ['NORM.DIST', 2], ['NORM.INV', 1], ['NORM.S.DIST', 2], ['NORM.S.INV', 1], ['NORMSDIST', 1],
  ['NPER', 10], ['NUMBERVALUE', 5], ['PERCENTILE', 1], ['PERCENTILE.INC', 1], ['PERCENTRANK', 4], ['PMT', 9], ['PPMT', 4], ['PRICE', 49], ['PRODUCT', 9], ['PROPER', 3],
  ['PV', 6], ['QUARTILE', 1], ['QUARTILE.INC', 1], ['QUOTIENT', 10], ['RANK.EQ', 0], ['RATE', 3], ['REDUCE', 0], ['REPLACE', 10], ['ROWS', 11], ['RRI', 1],
  ['RSQ', 1], ['SCAN', 0], ['SEARCH', 8], ['SECOND', 3], ['SEQUENCE', 4], ['SLN', 1], ['SLOPE', 1], ['SORT', 4], ['SORTBY', 0], ['STDEV.P', 1],
  ['STDEV.S', 1], ['STDEVP', 1], ['SUMIFS', 7], ['SUMSQ', 11], ['SWITCH', 3], ['SYD', 2], ['TBILLPRICE', 25], ['TBILLYIELD', 25], ['TEXTJOIN', 0], ['TRANSPOSE', 10],
  ['TRUNC', 9], ['TYPE', 4], ['UNIQUE', 3], ['VALUE', 4], ['VAR.P', 1], ['VAR.S', 1], ['VARP', 10], ['VDB', 6], ['WEEKDAY', 0], ['WEEKNUM', 10],
  ['WORKDAY', 6], ['WORKDAY.INTL', 3], ['XIRR', 2], ['XLOOKUP', 4], ['XMATCH', 0], ['XNPV', 1], ['XOR', 3], ['YIELD', 49],
])
