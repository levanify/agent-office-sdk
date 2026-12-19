import { everydayDifferences } from './differences-everyday.mjs'
import { textAndLookupDifferences } from './differences-text-lookup.mjs'
const dates = ['DATE', 'DATEVALUE', 'DAY', 'DAYS', 'EDATE', 'EOMONTH', 'HOUR', 'MINUTE', 'SECOND', 'TIME', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM', 'WORKDAY', 'WORKDAY.INTL', 'YEARFRAC', 'MONTH', 'YEAR']
const samples = ['AVERAGEA', 'GEOMEAN', 'HARMEAN', 'MAXA', 'MEDIAN', 'MIN', 'MINA', 'STDEV', 'STDEV.P', 'STDEV.S', 'STDEVP', 'VAR', 'VAR.P', 'VAR.S', 'VARP', 'CORREL', 'COVARIANCE.P', 'COVARIANCE.S', 'INTERCEPT', 'RSQ', 'SLOPE', 'COUNTIF', 'COUNTIFS', 'MINIFS', 'LARGE', 'SMALL']
const isError = (value) => typeof value === 'string' && value.startsWith('#')

// Where LibreOffice gives another answer than Excel. `names: 'all'` stands for every function. `within` is the tolerance for functions that search for an answer. `many` asks for 60 cases and more.
export const differences = [
  { names: 'all', why: 'LibreOffice has an error of its own for an input that is not allowed (Err:502) and saves it as #VALUE!. Excel says #NUM!. So for these calls only the fact that there is an error is proven', when: (_, we, they) => we === '#NUM!' && they === '#VALUE!' },
  { names: dates, why: 'LibreOffice has dates before 1900 and after 9999. Excel has none', when: (_, we, they) => we === '#NUM!' && !isError(they) },
  { names: ['DATE'], why: 'Excel adds 1900 to every year below 1900, LibreOffice only guesses the century of two digits', when: (formula) => /^DATE\((\d{1,2}|C4),/.test(formula) },
  { names: ['DATEVALUE'], why: 'LibreOffice reads no full name of a month without its own pattern, and its 1900 has no 29 February', when: (formula) => /5 March 2021|1\/2\/1900/.test(formula) },
  { names: ['DAYS', 'TIME'], why: 'Excel drops the part of a day, and the part of an hour or minute', when: (formula) => /10\.9|1\.9/.test(formula) },
  { names: ['MINUTE'], why: 'Excel rounds to the nearest second first, so 52:59.65 is 53 minutes. LibreOffice says 52 minutes and 0 seconds', when: (_, we, they) => we === (they + 1) % 60 },
  { names: ['NETWORKDAYS', 'NETWORKDAYS.INTL', 'WORKDAY', 'WORKDAY.INTL'], why: 'Excel refuses a holiday that is a text and not a date, LibreOffice passes over it', when: (formula) => formula.includes('R1') },
  { names: ['WEEKNUM'], why: 'Excel counts from 1 January of the same year, so December never falls in week 1. LibreOffice does so for some kinds of week', when: (_, we, they) => we >= 53 && they === 1 },
  { names: ['DATEDIF'], why: 'For "yd" Excel puts the end date in the year of the start, LibreOffice the start in the year of the end. They differ by one day when a leap day lies in one of the two', when: (formula, we, they) => /"yd"/i.test(formula) && Math.abs(we - they) === 1 },
  { names: samples, why: 'LibreOffice keeps TRUE and FALSE in cells as numbers and drops a cell with an empty text. Excel passes over TRUE and FALSE in a range, and counts the empty text in the A functions and in COUNTIF', when: (formula) => /\b(C1:C10|T1:T4|O1:O12)\b/.test(formula) },
  { names: samples, why: 'Excel reads a number that is typed as a text in the call itself, LibreOffice refuses it', when: (formula) => /[(,]"(2|3|7|x)"/.test(formula) },
  { names: ['CORREL', 'COVARIANCE.P', 'COVARIANCE.S', 'INTERCEPT', 'RSQ', 'SLOPE', 'FORECAST', 'FORECAST.LINEAR', 'LINEST', 'TREND', 'MODE', 'GEOMEAN', 'PERCENTRANK'], why: 'Excel documents #N/A for lists of another length, for no repeated number and for a number outside the list, #REF! for LINEST and TREND, #DIV/0! for too few numbers. LibreOffice says #VALUE! for all', when: (_, we, they) => they === '#VALUE!' && isError(we) },
  { names: ['GEOMEAN'], why: 'Excel documents #NUM! when a number is 0 or less, and has no mean of nothing. LibreOffice says 0', when: (_, we, they) => isError(we) && they === 0 },
  { names: ['MODE'], why: 'Of numbers that occur equally often Excel takes the first in the list, LibreOffice the smallest', when: (_, we, they) => they < we },
  { names: ['COUNTIF', 'COUNTIFS'], why: 'In Excel the number 10 as a condition also counts the text 10', when: (formula) => formula.includes('I1:I8,10') },
  { names: ['QUARTILE', 'QUARTILE.INC'], why: 'Excel drops the part of a quarter before it looks whether the quarter exists', when: (formula) => formula.includes('-0.1') },
  { names: ['PERCENTRANK'], why: 'Excel cuts the digits off as its examples show (0.666 for two thirds), LibreOffice rounds', when: (_, we, they) => they > we && they - we < 0.11 },
  { names: ['LINEST'], why: 'For points exactly on a line the errors are 0 but for the last digits, and F is 0 divided by almost 0', when: (formula, we) => formula.includes('S26:X26') && (Math.abs(we) < 1e-12 || we > 1e25) },
  { names: ['RATE', 'IRR', 'XIRR'], within: 1e-7 },
  { names: ['YIELD'], within: 1e-6 },
  { names: ['YIELD'], why: 'LibreOffice gives up when the yield is below zero. The price worked out by hand from our yield is the price that was given', when: (_, we, they) => typeof we === 'number' && we < 0 && isError(they) },
  { names: ['IPMT', 'PPMT', 'CUMIPMT', 'CUMPRINC', 'PMT', 'DB', 'VDB'], within: 1e-9 },
  { names: ['NPER', 'NPV', 'MIRR', 'XNPV', 'XIRR', 'IRR', 'RATE'], why: 'Both give an error, of another kind: LibreOffice says #VALUE! or #NUM! where Excel divides by zero or passes on the error in the list', when: (_, we, they) => isError(we) && isError(they) },
  { names: ['NPV', 'MIRR', 'IRR'], why: 'LibreOffice counts TRUE and FALSE in a range, and reads no typed text', when: (formula) => /C1:C10|"5"/.test(formula) },
  { names: ['MIRR'], why: 'Without income Excel gives -1, as it saved in a file of Apache POI', when: (_, we, they) => we === -1 && isError(they) },
  { names: ['EFFECT', 'SYD', 'XNPV', 'DB'], why: 'Excel documents #NUM! for a rate of 0, for a year outside the life (DB too), and for a rate of 0 or less and dates before the first. LibreOffice works something out', when: (_, we, they) => we === '#NUM!' && !isError(they) },
  { names: ['DB', 'DDB', 'VDB'], why: 'LibreOffice refuses a life over 1200 (DB), a first period under 1 and a salvage above the cost. Excel takes them', when: (formula, we, they) => isError(they) && !isError(we) || /,0\.5(,\d+)?\)$/.test(formula) },
  { names: ['VDB'], why: 'Excel starts a new asset with the remaining cost when the start is inside a year, so the parts of a year do not add up to the year. LibreOffice shares each year out evenly', when: (formula) => /^VDB\([\d.]+,[\d.]+,[\d.]+,\d+\.\d/.test(formula) },
  { names: ['PRICE', 'YIELD'], why: 'For bases 2 and 3 Excel waits the length of the period less the days so far. LibreOffice counts the real days to the next coupon', when: (formula) => /,[23]\)$/.test(formula) },
  { names: ['PRICE', 'YIELD'], why: 'Excel documents a formula of its own, without compound interest, when one coupon is left. LibreOffice uses the general one', when: (formula) => /^\w+\(DATE\((\d+),.*?\),DATE\(\1,/.test(formula) },
  { names: ['IRR'], why: 'LibreOffice accepts a rate below -100%', when: (_, we, they) => they < -1 },
  { names: ['RATE', 'IRR'], why: 'Each gives up on other calls', when: (_, we, they) => isError(we) !== isError(they) },
  { names: ['DURATION', 'MDURATION'], why: 'Excel documents the wait as a part of a coupon period. LibreOffice takes it from the years between the dates, which is the same only for bases 0 and 4 and away from the end of a month', when: (formula, we, they) => /,[123]\)$/.test(formula) || Math.abs(we - they) < 0.006 },
  { names: ['ACCRINT'], why: 'Excel adds up the parts of the coupon periods. LibreOffice takes the years between the dates and looks at no coupon', when: (_, we, they) => Math.abs(we - they) < 0.15 * Math.abs(they) },
  { names: ['TBILLPRICE', 'TBILLYIELD'], why: 'Excel documents the real days between the dates (98.45 in its example). LibreOffice counts months of 30 days and one day more, and has no limit at 0. An independent calculation of the documented formula gives the answers in finance-documented-cases.data.ts', when: () => true },
  { names: ['YEARFRAC', 'DAYS360', 'PRICE', 'YIELD', 'DURATION', 'MDURATION', 'ACCRINT', 'DISC', 'COUPNUM', 'COUPPCD', 'COUPNCD', 'COUPDAYS', 'COUPDAYBS', 'TBILLPRICE', 'TBILLYIELD', 'XIRR', 'IRR', 'XNPV'], many: true },
  ...textAndLookupDifferences, ...everydayDifferences,
]
export const concerns = (difference, name) => difference.names === 'all' || difference.names.includes(name)
